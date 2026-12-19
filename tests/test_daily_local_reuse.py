from __future__ import annotations

import hashlib
import shutil
import subprocess
import tempfile
import unittest
import json
import jingdezhen_air.workflows.daily_charts as daily_charts
from concurrent.futures import ThreadPoolExecutor
from copy import deepcopy
from datetime import date, datetime
from pathlib import Path
from threading import Event
from unittest.mock import patch

from jingdezhen_air.workflows.daily_charts import (
    TARGET_STATIONS,
    parse_dust_accumulation,
    parse_hourly,
    prepare_daily_materials,
)
from jingdezhen_air.storage.official_validators import (
    DailyOfficialValidationError,
    validate_dust_reference_export,
    validate_province_hourly_qc_export,
)
from jingdezhen_air.workflows.daily_ledger_only import (
    DailyLedgerOnlyError,
    build_dust_reference_query,
    load_ledger_only_materials,
)
from jingdezhen_air.storage.city_daily import load_ledger as load_city_ledger
from jingdezhen_air.storage.city_daily import materialize_city_daily as materialize_city_ledger
from jingdezhen_air.storage.official_cache import (
    OfficialReportCacheError,
    acquire_official_report,
    get_cached_official_report,
    is_official_xls,
    load_report_cache_index,
    register_official_report,
)
from jingdezhen_air.storage.station_hourly import (
    POLLUTANTS,
    acquire_four_station_hourly_window,
    apply_manual_quality_actions,
    build_hourly_payload_from_ledger,
    export_station_hourly_manual_workbook,
    get_hourly_payload_offline,
    import_excel_manual_quality_actions,
    import_four_station_official_export,
    load_hourly_ledger,
    merge_hourly_records,
    query_hourly_records,
)


PROJECT = Path(__file__).resolve().parents[1]
REAL_REFERENCE = (
    PROJECT
    / "每日图表归档"
    / "2026-08-28"
    / "20260828_080905"
    / "下载数据"
    / "剔沙审核_新标准_年同期_2025-01-01_2025-08-27.xls"
)
REAL_HOURLY_0827 = (
    PROJECT
    / "每日图表归档"
    / "2026-08-27"
    / "20260827_080005"
    / "下载数据"
    / "四国控站小时值_2026-08-26_01至2026-08-27_07.xls"
)
REAL_HOURLY_0828 = (
    PROJECT
    / "每日图表归档"
    / "2026-08-28"
    / "20260828_080905"
    / "下载数据"
    / "四国控站小时值_2026-08-27_01至2026-08-28_07.xls"
)
REAL_QC_0827 = (
    PROJECT
    / "历史归档"
    / "开发验证"
    / "business_rule_regression"
    / "online_corrected_qc"
    / "2026-08-28"
    / "20260829_092459"
    / "下载数据"
    / "全省国控站小时质控_2026-08-27_01至2026-08-28_00.xls"
)
REAL_STATIONS_0827 = REAL_QC_0827.with_name("national_stations.json")
LEGACY_QC_0827 = (
    PROJECT
    / "每日图表归档"
    / "2026-08-28"
    / "20260828_080905"
    / "下载数据"
    / "全省国控站小时质控_2026-08-27_00至23.xls"
)
REAL_YEAR_REFERENCE_0826 = (
    PROJECT
    / "每日图表归档"
    / "2026-08-27"
    / "20260827_080005"
    / "下载数据"
    / "剔沙审核_新标准_年同期_2025-01-01_2025-08-26.xls"
)
REAL_MONTH_REFERENCE = REAL_REFERENCE.with_name(
    "剔沙审核_新标准_月同期_2025-08-01_2025-08-27.xls"
)
REAL_CITY_RAW_0827 = REAL_REFERENCE.with_name(
    "city_daily_raw_2026-08-01_2026-08-27.xls"
)


# 取得真实报表中的站名作为测试对照。
def real_station_names() -> list[str]:
    payload = json.loads(REAL_STATIONS_0827.read_text(encoding="utf-8"))
    return [str(item["name"]) for item in payload["stations"]]


class OfficialReportCacheTests(unittest.TestCase):
    # 验证先用旧归档，随后命中长期缓存，无需联网。
    def test_existing_archive_then_long_term_cache_avoids_download(self) -> None:
        self.assertTrue(REAL_REFERENCE.is_file())
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            history = root / "history"
            history.mkdir()
            filename = REAL_REFERENCE.name
            shutil.copy2(REAL_REFERENCE, history / filename)
            index = root / "private" / "index.json"
            cache = root / "cache"
            query = {"report_type": "year", "start": "2025-01-01", "end": "2025-08-27"}
            calls = 0

            # 替代下载入口，检查本地命中是否仍触发下载。
            def downloader(destination: Path) -> Path:
                nonlocal calls
                calls += 1
                shutil.copy2(REAL_REFERENCE, destination)
                return destination

            first, first_audit = acquire_official_report(
                index_path=index,
                cache_root=cache,
                category="dust_reference",
                query=query,
                destination=root / "run1" / filename,
                validator=lambda path: is_official_xls(path) and path.stat().st_size > 1000,
                downloader=downloader,
                historical_roots=[history],
            )
            second, second_audit = acquire_official_report(
                index_path=index,
                cache_root=cache,
                category="dust_reference",
                query=query,
                destination=root / "run2" / filename,
                validator=lambda path: is_official_xls(path) and path.stat().st_size > 1000,
                downloader=downloader,
            )

            self.assertEqual(calls, 0)
            self.assertEqual(first_audit["status"], "reused_existing_archive")
            self.assertEqual(second_audit["status"], "reused_long_term_cache")
            self.assertEqual(first.read_bytes(), REAL_REFERENCE.read_bytes())
            self.assertEqual(second.read_bytes(), REAL_REFERENCE.read_bytes())

    # 验证新请求只下载一次。
    def test_new_request_downloads_once_and_is_then_reused(self) -> None:
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            index = root / "private" / "index.json"
            cache = root / "cache"
            query = {"report_type": "year", "start": "2025-01-01", "end": "2025-08-28"}
            calls = 0

            # 模拟首次取材并跟踪下载次数。
            def downloader(destination: Path) -> Path:
                nonlocal calls
                calls += 1
                destination.parent.mkdir(parents=True, exist_ok=True)
                shutil.copy2(REAL_REFERENCE, destination)
                return destination

            _, first_audit = acquire_official_report(
                index_path=index,
                cache_root=cache,
                category="dust_reference",
                query=query,
                destination=root / "run1" / "new-cutoff.xls",
                validator=lambda path: is_official_xls(path),
                downloader=downloader,
            )
            _, second_audit = acquire_official_report(
                index_path=index,
                cache_root=cache,
                category="dust_reference",
                query=query,
                destination=root / "run2" / "new-cutoff.xls",
                validator=lambda path: is_official_xls(path),
                downloader=downloader,
            )

            self.assertEqual(calls, 1)
            self.assertEqual(first_audit["status"], "downloaded_and_cached")
            self.assertEqual(second_audit["status"], "reused_long_term_cache")

    # 验证手工件必须为官方原始 XLS。
    def test_manual_file_must_be_an_untouched_official_xls(self) -> None:
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            manual = root / "manual"
            manual.mkdir()
            filename = "expected.xls"
            (manual / filename).write_text("simplified spreadsheet", encoding="utf-8")
            with self.assertRaises(OfficialReportCacheError):
                acquire_official_report(
                    index_path=root / "index.json",
                    cache_root=root / "cache",
                    category="dust_reference",
                    query={"id": 1},
                    destination=root / "run" / filename,
                    validator=lambda path: True,
                    downloader=lambda destination: destination,
                    manual_directory=manual,
                )

    # 验证有效手工件进入统一缓存流程。
    def test_valid_manual_official_export_uses_same_cache_path(self) -> None:
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            manual = root / "manual"
            manual.mkdir()
            shutil.copy2(REAL_REFERENCE, manual / REAL_REFERENCE.name)
            calls = 0

            # 拦截手工件命中后不应发生的下载。
            def downloader(destination: Path) -> Path:
                nonlocal calls
                calls += 1
                return destination

            acquired, audit = acquire_official_report(
                index_path=root / "private" / "index.json",
                cache_root=root / "cache",
                category="dust_reference",
                query={"type": "year", "start": "2025-01-01", "end": "2025-08-27"},
                destination=root / "run" / REAL_REFERENCE.name,
                validator=lambda path: validate_dust_reference_export(
                    path,
                    start_date=date(2025, 1, 1),
                    end_date=date(2025, 8, 27),
                    structure_parser=parse_dust_accumulation,
                ),
                downloader=downloader,
                manual_directory=manual,
            )
            self.assertEqual(calls, 0)
            self.assertEqual(audit["status"], "reused_manual_official_export")
            self.assertEqual(acquired.read_bytes(), REAL_REFERENCE.read_bytes())

    # 验证离线缓存要求精确查询条件。
    def test_strict_offline_cache_reader_requires_exact_query(self) -> None:
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            exact = {"type": "year", "start": "2025-01-01", "end": "2025-08-27"}
            acquire_official_report(
                index_path=root / "index.json",
                cache_root=root / "cache",
                category="dust_reference",
                query=exact,
                destination=root / "run" / REAL_REFERENCE.name,
                validator=lambda path: is_official_xls(path),
                downloader=lambda destination: shutil.copy2(REAL_REFERENCE, destination),
            )
            before = (root / "index.json").read_bytes()
            cached, audit = get_cached_official_report(
                index_path=root / "index.json",
                category="dust_reference",
                query=exact,
                validator=lambda path: is_official_xls(path),
            )
            self.assertEqual(cached.read_bytes(), REAL_REFERENCE.read_bytes())
            self.assertTrue(audit["offline"])
            self.assertEqual((root / "index.json").read_bytes(), before)
            with self.assertRaises(OfficialReportCacheError):
                get_cached_official_report(
                    index_path=root / "index.json",
                    category="dust_reference",
                    query={**exact, "end": "2025-08-28"},
                    validator=lambda path: is_official_xls(path),
                )


class FourStationHourlyLedgerTests(unittest.TestCase):
    # 构造该用例隔离的台账和工作簿路径。
    def _paths(self, root: Path) -> tuple[Path, Path]:
        return root / "private" / "hourly.json", root / "cache"

    # 验证正常、剔除、替换和恢复操作保留原始值。
    def test_manual_normal_exclude_replace_preserve_raw_and_restore(self) -> None:
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            ledger_path, cache_root = self._paths(root)
            import_four_station_official_export(
                ledger_path=ledger_path,
                cache_root=cache_root,
                source_path=REAL_HOURLY_0828,
                expected_stations=TARGET_STATIONS,
                origin="test",
            )
            ledger = load_hourly_ledger(ledger_path)
            station = TARGET_STATIONS[0]
            time_key, record = next(
                (key, item)
                for key, item in ledger["records"][station].items()
                if item["pollutants"]["PM2.5"]["raw_numeric"] is not None
            )
            cell = record["pollutants"]["PM2.5"]
            raw_snapshot = {
                key: deepcopy(cell[key])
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
            raw_value = float(cell["raw_numeric"])

            # 按用例给定动作更新同一份小时台账。
            def apply(action: str, value: float | None = None) -> float | None:
                apply_manual_quality_actions(
                    ledger,
                    [
                        {
                            "station": station,
                            "observation_datetime": time_key,
                            "pollutant": "PM2.5",
                            "manual_action": action,
                            "manual_value": value,
                            "manual_note": f"test-{action}",
                        }
                    ],
                    source_workbook=root / "manual.xlsx",
                )
                payload = build_hourly_payload_from_ledger(
                    ledger,
                    stations=TARGET_STATIONS,
                    start_date=date(2026, 8, 27),
                    end_date=date(2026, 8, 28),
                )
                station_row = next(
                    item
                    for item in payload["pollutants"]["PM2.5"]
                    if item["station"] == station
                )
                hour_index = next(
                    index
                    for index, item in enumerate(payload["hours"])
                    if item["time"] == time_key
                )
                return station_row["values"][hour_index]

            self.assertEqual(apply("normal"), raw_value)
            self.assertIsNone(apply("exclude"))
            self.assertEqual(apply("replace", 123.0), 123.0)
            self.assertEqual(apply("normal"), raw_value)
            self.assertEqual(
                {
                    key: cell[key]
                    for key in raw_snapshot
                },
                raw_snapshot,
            )
            manual_history = [
                item
                for item in ledger["change_history"]
                if item.get("change_type") == "manual_hourly_quality_control"
            ]
            self.assertEqual(len(manual_history), 4)
            self.assertEqual(manual_history[0]["raw_numeric"], raw_value)

    # 验证官方原始值更新仍保留人工替换。
    def test_later_official_raw_update_preserves_manual_replace(self) -> None:
        original = {
            "station": TARGET_STATIONS[0],
            "time": datetime(2026, 8, 27, 12).isoformat(),
            "pollutants": {
                pollutant: {
                    "value": 10.0,
                    "heatmap_value": 10.0,
                    "raw_numeric": 10.0,
                    "raw_text": "10",
                    "quality_flag": None,
                    "quality_marker": None,
                    "is_plain_numeric": True,
                    "manual_action": "normal",
                    "manual_value": None,
                    "manual_note": "",
                    "effective_value": 10.0,
                }
                for pollutant in POLLUTANTS
            },
        }
        changed = deepcopy(original)
        changed["pollutants"]["PM2.5"].update(
            value=11.0,
            heatmap_value=11.0,
            raw_numeric=11.0,
            raw_text="11",
            effective_value=11.0,
        )
        ledger = {
            "version": 1,
            "updated_at": None,
            "records": {},
            "official_exports": {},
            "source_registry": {},
            "change_history": [],
        }
        merge_hourly_records(
            ledger, [original], export_id="old", imported_at="2026-08-28T08:00:00+08:00"
        )
        apply_manual_quality_actions(
            ledger,
            [
                {
                    "station": TARGET_STATIONS[0],
                    "observation_datetime": original["time"],
                    "pollutant": "PM2.5",
                    "manual_action": "replace",
                    "manual_value": 7,
                    "manual_note": "confirmed",
                }
            ],
            source_workbook=Path("manual.xlsx"),
        )
        merge_hourly_records(
            ledger, [changed], export_id="new", imported_at="2026-08-28T09:00:00+08:00"
        )
        cell = ledger["records"][TARGET_STATIONS[0]][original["time"]][
            "pollutants"
        ]["PM2.5"]
        self.assertEqual(cell["raw_numeric"], 11.0)
        self.assertEqual(cell["manual_action"], "replace")
        self.assertEqual(cell["manual_value"], 7.0)
        self.assertEqual(cell["effective_value"], 7.0)

    # 验证年度工作簿编辑和恢复影响离线结果。
    def test_annual_excel_manual_action_changes_offline_payload_and_restores(self) -> None:
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            ledger_path, cache_root = self._paths(root)
            import_four_station_official_export(
                ledger_path=ledger_path,
                cache_root=cache_root,
                source_path=REAL_HOURLY_0828,
                expected_stations=TARGET_STATIONS,
                origin="test",
            )
            ledger = load_hourly_ledger(ledger_path)
            station = TARGET_STATIONS[0]
            time_key, record = next(
                (key, item)
                for key, item in ledger["records"][station].items()
                if item["pollutants"]["PM2.5"]["raw_numeric"] is not None
            )
            raw_value = float(record["pollutants"]["PM2.5"]["raw_numeric"])
            workbook = root / "空气质量数据台账" / "2026" / "小时台账.xlsx"
            export_station_hourly_manual_workbook(
                project_dir=PROJECT,
                ledger_path=ledger_path,
                year=2026,
                workbook_path=workbook,
            )
            node = (
                Path.home()
                / ".cache"
                / "codex-runtimes"
                / "codex-primary-runtime"
                / "dependencies"
                / "node"
                / "bin"
                / "node.exe"
            )

            inspected = subprocess.run(
                [
                    str(node),
                    str(
                        PROJECT
                        / "chart_runtime"
                        / "ledger_export_runtime"
                        / "stage3_test_edit_station_hourly_ledger.mjs"
                    ),
                    str(workbook),
                    station,
                    time_key,
                    "PM2.5",
                    "__inspect__",
                ],
                cwd=PROJECT,
                capture_output=True,
                text=True,
                encoding="utf-8",
                errors="replace",
                check=False,
            )
            self.assertEqual(inspected.returncode, 0, inspected.stderr)
            workbook_info = json.loads(inspected.stdout.strip().splitlines()[-1])
            self.assertEqual(workbook_info["rowCount"], 31 * len(TARGET_STATIONS))
            self.assertEqual(len(workbook_info["actionHeaders"]), len(POLLUTANTS))
            self.assertEqual(workbook_info["nonBlankActionCount"], 0)
            self.assertRegex(
                workbook_info["firstObservation"],
                r"^2026-08-27 \d{2}:\d{2}$",
            )
            self.assertEqual(
                [item["station"] for item in workbook_info["firstBlock"]],
                list(TARGET_STATIONS),
            )
            self.assertEqual(
                len({item["observation"] for item in workbook_info["firstBlock"]}),
                1,
            )
            self.assertEqual(
                [item["station"] for item in workbook_info["lastBlock"]],
                list(TARGET_STATIONS),
            )
            self.assertEqual(
                len({item["observation"] for item in workbook_info["lastBlock"]}),
                1,
            )

            # 按当前场景改写临时工作簿。
            def edit(action: str, value: str = "", note: str = "") -> None:
                completed = subprocess.run(
                    [
                        str(node),
                        str(
                            PROJECT
                            / "chart_runtime"
                            / "ledger_export_runtime"
                            / "stage3_test_edit_station_hourly_ledger.mjs"
                        ),
                        str(workbook),
                        station,
                        time_key,
                        "PM2.5",
                        action,
                        value,
                        note,
                    ],
                    cwd=PROJECT,
                    capture_output=True,
                    text=True,
                    encoding="utf-8",
                    errors="replace",
                    check=False,
                )
                self.assertEqual(completed.returncode, 0, completed.stderr)

            # 读取编辑后制图输入中的目标值。
            def payload_value() -> float | None:
                payload, _audit = get_hourly_payload_offline(
                    ledger_path=ledger_path,
                    stations=TARGET_STATIONS,
                    start_date=date(2026, 8, 27),
                    end_date=date(2026, 8, 28),
                )
                row = next(
                    item
                    for item in payload["pollutants"]["PM2.5"]
                    if item["station"] == station
                )
                index = next(
                    index
                    for index, item in enumerate(payload["hours"])
                    if item["time"] == time_key
                )
                return row["values"][index]

            edit("exclude", note="异常小时剔除")
            excluded = import_excel_manual_quality_actions(
                project_dir=PROJECT,
                ledger_path=ledger_path,
                year=2026,
                workbook_path=workbook,
            )
            self.assertEqual(excluded["changed"], 1)
            self.assertEqual(excluded["inspected_row_count"], 31 * len(TARGET_STATIONS))
            self.assertIsNone(payload_value())
            after_exclude = load_hourly_ledger(ledger_path)["records"][station][time_key][
                "pollutants"
            ]["PM2.5"]
            self.assertEqual(after_exclude["raw_numeric"], raw_value)

            edit("replace", "7", "人工替换")
            replaced = import_excel_manual_quality_actions(
                project_dir=PROJECT,
                ledger_path=ledger_path,
                year=2026,
                workbook_path=workbook,
            )
            self.assertEqual(replaced["changed"], 1)
            self.assertEqual(payload_value(), 7.0)

            edit("normal")
            restored = import_excel_manual_quality_actions(
                project_dir=PROJECT,
                ledger_path=ledger_path,
                year=2026,
                workbook_path=workbook,
            )
            self.assertEqual(restored["changed"], 1)
            self.assertEqual(payload_value(), raw_value)
            final_cell = load_hourly_ledger(ledger_path)["records"][station][time_key][
                "pollutants"
            ]["PM2.5"]
            self.assertEqual(final_cell["raw_numeric"], raw_value)
            self.assertEqual(final_cell["manual_action"], "normal")
            self.assertGreaterEqual(
                len(
                    [
                        item
                        for item in load_hourly_ledger(ledger_path)["change_history"]
                        if item.get("change_type")
                        == "manual_hourly_quality_control"
                    ]
                ),
                3,
            )

    # 验证缺少人工工作簿时可用原始值。
    def test_missing_manual_excel_uses_raw_without_error(self) -> None:
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            ledger_path, cache_root = self._paths(root)
            import_four_station_official_export(
                ledger_path=ledger_path,
                cache_root=cache_root,
                source_path=REAL_HOURLY_0828,
                expected_stations=TARGET_STATIONS,
                origin="test",
            )
            result = import_excel_manual_quality_actions(
                project_dir=PROJECT,
                ledger_path=ledger_path,
                year=2026,
                workbook_path=root / "missing.xlsx",
            )
            self.assertEqual(result["status"], "workbook_not_created")
            payload, _audit = get_hourly_payload_offline(
                ledger_path=ledger_path,
                stations=TARGET_STATIONS,
                start_date=date(2026, 8, 27),
                end_date=date(2026, 8, 28),
            )
            self.assertEqual(
                payload,
                parse_hourly(
                    REAL_HOURLY_0828,
                    start_date=date(2026, 8, 27),
                    end_date=date(2026, 8, 28),
                ),
            )

    # 验证在线与纯台账模式取得一致的有效值。
    def test_online_acquisition_and_ledger_only_use_same_effective_payload(self) -> None:
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            ledger_path, cache_root = self._paths(root)
            history = root / "history"
            history.mkdir()
            shutil.copy2(REAL_HOURLY_0828, history / REAL_HOURLY_0828.name)
            archived, _raw_payload, _audit = acquire_four_station_hourly_window(
                ledger_path=ledger_path,
                cache_root=cache_root,
                archive_roots=[history],
                manual_directory=root / "manual",
                destination=root / "run" / REAL_HOURLY_0828.name,
                stations=TARGET_STATIONS,
                start_date=date(2026, 8, 27),
                end_date=date(2026, 8, 28),
                downloader=lambda _destination: (_ for _ in ()).throw(
                    AssertionError("complete online acquisition should reuse local raw")
                ),
            )
            self.assertTrue(archived.is_file())
            workbook = root / "hourly.xlsx"
            export_station_hourly_manual_workbook(
                project_dir=PROJECT,
                ledger_path=ledger_path,
                year=2026,
                workbook_path=workbook,
            )
            ledger = load_hourly_ledger(ledger_path)
            station = TARGET_STATIONS[0]
            time_key, record = next(
                (key, item)
                for key, item in ledger["records"][station].items()
                if item["pollutants"]["PM2.5"]["raw_numeric"] is not None
            )
            apply_manual_quality_actions(
                ledger,
                [
                    {
                        "station": station,
                        "observation_datetime": time_key,
                        "pollutant": "PM2.5",
                        "manual_action": "replace",
                        "manual_value": 7,
                        "manual_note": "test online/offline equality",
                    }
                ],
                source_workbook=workbook,
            )
            from jingdezhen_air.storage.station_hourly import save_hourly_ledger

            save_hourly_ledger(ledger_path, ledger)
            online_payload = build_hourly_payload_from_ledger(
                load_hourly_ledger(ledger_path),
                stations=TARGET_STATIONS,
                start_date=date(2026, 8, 27),
                end_date=date(2026, 8, 28),
            )
            offline_payload, offline_audit = get_hourly_payload_offline(
                ledger_path=ledger_path,
                stations=TARGET_STATIONS,
                start_date=date(2026, 8, 27),
                end_date=date(2026, 8, 28),
            )
            self.assertEqual(online_payload, offline_payload)
            self.assertTrue(offline_audit["offline"])
            self.assertIn(7.0, online_payload["pollutants"]["PM2.5"][0]["values"])

    # 验证渲染器不重复应用小时审核动作。
    def test_renderer_does_not_reapply_hourly_manual_audit_actions(self) -> None:
        for relative in (
            "chart_runtime/update_excel_native.ps1",
            "chart_runtime/update_original_template.mjs",
            "chart_runtime/build_daily_charts.mjs",
        ):
            source = (PROJECT / relative).read_text(encoding="utf-8")
            self.assertNotIn("manual_action", source)
            self.assertNotIn("manual_value", source)

    # 验证首次导入与旧结果一致并保留标记。
    def test_first_import_matches_legacy_payload_and_preserves_markers(self) -> None:
        self.assertTrue(REAL_HOURLY_0828.is_file())
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            ledger_path, cache_root = self._paths(root)
            result = import_four_station_official_export(
                ledger_path=ledger_path,
                cache_root=cache_root,
                source_path=REAL_HOURLY_0828,
                expected_stations=TARGET_STATIONS,
                origin="test_archive",
            )
            self.assertEqual(result["inserted"], 31 * len(TARGET_STATIONS))
            ledger = load_hourly_ledger(ledger_path)
            payload = build_hourly_payload_from_ledger(
                ledger,
                stations=TARGET_STATIONS,
                start_date=date(2026, 8, 27),
                end_date=date(2026, 8, 28),
            )
            legacy = parse_hourly(
                REAL_HOURLY_0828,
                start_date=date(2026, 8, 27),
                end_date=date(2026, 8, 28),
            )
            self.assertEqual(payload, legacy)

            cells = [
                cell
                for station_records in ledger["records"].values()
                for record in station_records.values()
                for cell in record["pollutants"].values()
            ]
            flagged = [cell for cell in cells if cell["quality_flag"]]
            self.assertTrue(flagged)
            self.assertTrue(any(cell["value"] is not None for cell in flagged))
            self.assertTrue(all(cell["heatmap_value"] is None for cell in flagged))
            self.assertTrue(all(cell["raw_text"] for cell in flagged))
            for record in next(iter(ledger["records"].values())).values():
                self.assertEqual(set(record["pollutants"]), set(POLLUTANTS))

    # 验证重叠窗口的小时记录去重。
    def test_overlapping_windows_are_deduplicated(self) -> None:
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            ledger_path, cache_root = self._paths(root)
            first = import_four_station_official_export(
                ledger_path=ledger_path,
                cache_root=cache_root,
                source_path=REAL_HOURLY_0827,
                expected_stations=TARGET_STATIONS,
                origin="test_archive",
            )
            second = import_four_station_official_export(
                ledger_path=ledger_path,
                cache_root=cache_root,
                source_path=REAL_HOURLY_0828,
                expected_stations=TARGET_STATIONS,
                origin="test_archive",
            )
            self.assertEqual(first["inserted"], 124)
            self.assertEqual(second["inserted"], 24 * 4)
            self.assertEqual(second["unchanged"] + second["changed"], 7 * 4)
            ledger = load_hourly_ledger(ledger_path)
            record_count = sum(len(item) for item in ledger["records"].values())
            self.assertEqual(record_count, (31 + 31 - 7) * 4)

    # 验证完整窗口直接复用，不完整窗口触发补取。
    def test_complete_window_is_reused_and_partial_window_uses_safe_fallback(self) -> None:
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            ledger_path, cache_root = self._paths(root)
            history = root / "history"
            history.mkdir()
            shutil.copy2(REAL_HOURLY_0827, history / REAL_HOURLY_0827.name)
            calls = 0

            # 模拟窗口补取并跟踪调用。
            def downloader(destination: Path) -> Path:
                nonlocal calls
                calls += 1
                destination.parent.mkdir(parents=True, exist_ok=True)
                shutil.copy2(REAL_HOURLY_0828, destination)
                return destination

            first_path, _, first_audit = acquire_four_station_hourly_window(
                ledger_path=ledger_path,
                cache_root=cache_root,
                archive_roots=[history],
                manual_directory=root / "manual",
                destination=root / "run1" / REAL_HOURLY_0827.name,
                stations=TARGET_STATIONS,
                start_date=date(2026, 8, 26),
                end_date=date(2026, 8, 27),
                downloader=downloader,
            )
            self.assertEqual(calls, 0)
            self.assertTrue(first_path.is_file())
            self.assertFalse(first_audit["downloaded"])

            second_path, second_payload, second_audit = acquire_four_station_hourly_window(
                ledger_path=ledger_path,
                cache_root=cache_root,
                archive_roots=[],
                manual_directory=root / "manual",
                destination=root / "run2" / REAL_HOURLY_0828.name,
                stations=TARGET_STATIONS,
                start_date=date(2026, 8, 27),
                end_date=date(2026, 8, 28),
                downloader=downloader,
            )
            self.assertEqual(calls, 1)
            self.assertTrue(second_path.is_file())
            self.assertTrue(second_audit["downloaded"])
            self.assertEqual(
                second_payload,
                parse_hourly(
                    REAL_HOURLY_0828,
                    start_date=date(2026, 8, 27),
                    end_date=date(2026, 8, 28),
                ),
            )

            _, _, repeated_audit = acquire_four_station_hourly_window(
                ledger_path=ledger_path,
                cache_root=cache_root,
                archive_roots=[],
                manual_directory=root / "manual",
                destination=root / "run3" / REAL_HOURLY_0828.name,
                stations=TARGET_STATIONS,
                start_date=date(2026, 8, 27),
                end_date=date(2026, 8, 28),
                downloader=downloader,
            )
            self.assertEqual(calls, 1)
            self.assertFalse(repeated_audit["downloaded"])
            ledger = load_hourly_ledger(ledger_path)
            self.assertEqual(
                sum(len(item) for item in ledger["records"].values()),
                (31 + 31 - 7) * 4,
            )

    # 验证变更可追溯且范围查询返回最新值。
    def test_changed_value_is_audited_and_range_query_returns_latest(self) -> None:
        original = {
            "station": TARGET_STATIONS[0],
            "time": datetime(2026, 8, 27, 12).isoformat(),
            "pollutants": {
                pollutant: {
                    "value": 10.0,
                    "heatmap_value": 10.0,
                    "raw_text": "10",
                    "quality_flag": None,
                    "is_plain_numeric": True,
                }
                for pollutant in POLLUTANTS
            },
        }
        changed = deepcopy(original)
        changed["pollutants"]["PM2.5"] = {
            "value": 11.0,
            "heatmap_value": 11.0,
            "raw_text": "11",
            "quality_flag": None,
            "is_plain_numeric": True,
        }
        ledger = {
            "version": 1,
            "updated_at": None,
            "records": {},
            "official_exports": {},
            "source_registry": {},
            "change_history": [],
        }
        first = merge_hourly_records(
            ledger, [original], export_id="old", imported_at="2026-08-28T08:00:00+08:00"
        )
        second = merge_hourly_records(
            ledger, [changed], export_id="new", imported_at="2026-08-28T09:00:00+08:00"
        )
        self.assertEqual(first["inserted"], 1)
        self.assertEqual(second["changed"], 1)
        self.assertEqual(len(ledger["change_history"]), 1)
        queried = query_hourly_records(
            ledger,
            stations=[TARGET_STATIONS[0]],
            start_time=datetime(2026, 8, 27, 12),
            end_time=datetime(2026, 8, 27, 12),
        )
        record = queried[TARGET_STATIONS[0]][datetime(2026, 8, 27, 12)]
        self.assertEqual(record["pollutants"]["PM2.5"]["value"], 11.0)
        self.assertEqual(record["source_exports"], ["old", "new"])

    # 验证手工小时报表进入同一台账。
    def test_manual_official_hourly_export_enters_same_ledger(self) -> None:
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            manual = root / "manual"
            manual.mkdir()
            shutil.copy2(REAL_HOURLY_0828, manual / REAL_HOURLY_0828.name)
            calls = 0

            # 替代网络请求以检查手工导入后的命中。
            def downloader(destination: Path) -> Path:
                nonlocal calls
                calls += 1
                return destination

            archived, payload, audit = acquire_four_station_hourly_window(
                ledger_path=root / "private" / "hourly.json",
                cache_root=root / "cache",
                archive_roots=[],
                manual_directory=manual,
                destination=root / "run" / REAL_HOURLY_0828.name,
                stations=TARGET_STATIONS,
                start_date=date(2026, 8, 27),
                end_date=date(2026, 8, 28),
                downloader=downloader,
            )
            self.assertEqual(calls, 0)
            self.assertEqual(audit["manual_import_count"], 1)
            self.assertTrue(archived.is_file())
            self.assertEqual(
                payload,
                parse_hourly(
                    REAL_HOURLY_0828,
                    start_date=date(2026, 8, 27),
                    end_date=date(2026, 8, 28),
                ),
            )

    # 验证离线读取需要记录但无需原导出件。
    def test_offline_hourly_reader_needs_records_but_not_original_export(self) -> None:
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            ledger_path, cache_root = self._paths(root)
            imported = import_four_station_official_export(
                ledger_path=ledger_path,
                cache_root=cache_root,
                source_path=REAL_HOURLY_0828,
                expected_stations=TARGET_STATIONS,
                origin="test",
            )
            Path(str(imported["cached_file"])).unlink()
            payload, audit = get_hourly_payload_offline(
                ledger_path=ledger_path,
                stations=TARGET_STATIONS,
                start_date=date(2026, 8, 27),
                end_date=date(2026, 8, 28),
            )
            self.assertEqual(
                payload,
                parse_hourly(
                    REAL_HOURLY_0828,
                    start_date=date(2026, 8, 27),
                    end_date=date(2026, 8, 28),
                ),
            )
            self.assertTrue(audit["offline"])

    # 验证离线缺记录时明确报错。
    def test_offline_hourly_reader_reports_missing_records(self) -> None:
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            ledger_path, cache_root = self._paths(root)
            import_four_station_official_export(
                ledger_path=ledger_path,
                cache_root=cache_root,
                source_path=REAL_HOURLY_0828,
                expected_stations=TARGET_STATIONS,
                origin="test",
            )
            ledger = load_hourly_ledger(ledger_path)
            del ledger["records"][TARGET_STATIONS[0]]["2026-08-27T01:00:00"]
            from jingdezhen_air.storage.station_hourly import save_hourly_ledger

            save_hourly_ledger(ledger_path, ledger)
            with self.assertRaisesRegex(Exception, "缺少.*部陶研所"):
                get_hourly_payload_offline(
                    ledger_path=ledger_path,
                    stations=TARGET_STATIONS,
                    start_date=date(2026, 8, 27),
                    end_date=date(2026, 8, 28),
                )


class ProvinceHourlyQcCacheTests(unittest.TestCase):
    # 验证真实导出覆盖所需日期和范围。
    def test_real_export_is_complete_for_exact_day_and_scope(self) -> None:
        result = validate_province_hourly_qc_export(
            REAL_QC_0827,
            target_date=date(2026, 8, 27),
            expected_station_names=real_station_names(),
        )
        self.assertEqual(result["station_count"], 49)
        self.assertEqual(result["record_count"], 49 * 24)
        self.assertEqual(result["window_start"], "2026-08-27T01:00:00")
        self.assertEqual(result["window_end"], "2026-08-28T00:00:00")
        self.assertTrue(result["complete"])

    # 验证拒绝旧的零至二十三时导出。
    def test_legacy_zero_to_23_export_is_rejected(self) -> None:
        with self.assertRaisesRegex(DailyOfficialValidationError, "时标范围不符"):
            validate_province_hourly_qc_export(
                LEGACY_QC_0827,
                target_date=date(2026, 8, 27),
                expected_station_names=real_station_names(),
            )

    # 验证拒绝日期或站点范围不符的报表。
    def test_wrong_date_or_station_scope_is_rejected(self) -> None:
        with self.assertRaises(DailyOfficialValidationError):
            validate_province_hourly_qc_export(
                REAL_QC_0827,
                target_date=date(2026, 8, 26),
                expected_station_names=real_station_names(),
            )
        with self.assertRaises(DailyOfficialValidationError):
            validate_province_hourly_qc_export(
                REAL_QC_0827,
                target_date=date(2026, 8, 27),
                expected_station_names=real_station_names()[:-1],
            )

    # 验证同日同范围复用完整原始表。
    def test_same_day_and_scope_reuses_full_raw_export(self) -> None:
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            history = root / "history"
            history.mkdir()
            shutil.copy2(REAL_QC_0827, history / REAL_QC_0827.name)
            names = real_station_names()
            query = {
                "date": "2026-08-27",
                "start_date": "2026-08-27",
                "end_date": "2026-08-28",
                "start_hour": 1,
                "end_hour": 0,
                "station_names": names,
                "ns_type": "1",
                "verity_state": "0",
            }
            calls = 0

            # 替代下载器，核对同日请求是否重复取材。
            def downloader(destination: Path) -> Path:
                nonlocal calls
                calls += 1
                shutil.copy2(REAL_QC_0827, destination)
                return destination

            validator = lambda path: validate_province_hourly_qc_export(
                path,
                target_date=date(2026, 8, 27),
                expected_station_names=names,
            )
            first, first_audit = acquire_official_report(
                index_path=root / "private" / "index.json",
                cache_root=root / "cache",
                category="province_hourly_pm25_qc",
                query=query,
                destination=root / "run1" / REAL_QC_0827.name,
                validator=validator,
                downloader=downloader,
                historical_roots=[history],
            )
            second, second_audit = acquire_official_report(
                index_path=root / "private" / "index.json",
                cache_root=root / "cache",
                category="province_hourly_pm25_qc",
                query=query,
                destination=root / "run2" / REAL_QC_0827.name,
                validator=validator,
                downloader=downloader,
            )
            self.assertEqual(calls, 0)
            self.assertEqual(first_audit["status"], "reused_existing_archive")
            self.assertEqual(second_audit["status"], "reused_long_term_cache")
            self.assertEqual(first.read_bytes(), REAL_QC_0827.read_bytes())
            self.assertEqual(second.read_bytes(), REAL_QC_0827.read_bytes())


class DustReferenceCacheTests(unittest.TestCase):
    # 为指定参考表提供校验函数。
    def _validator(self, start: date, end: date):
        return lambda path: validate_dust_reference_export(
            path,
            start_date=start,
            end_date=end,
            structure_parser=parse_dust_accumulation,
        )

    # 验证两类参考表都校验结构与日期。
    def test_both_reference_types_validate_exact_period_and_structure(self) -> None:
        for path, start in (
            (REAL_REFERENCE, date(2025, 1, 1)),
            (REAL_MONTH_REFERENCE, date(2025, 8, 1)),
        ):
            with self.subTest(path=path.name):
                result = validate_dust_reference_export(
                    path,
                    start_date=start,
                    end_date=date(2025, 8, 27),
                    structure_parser=parse_dust_accumulation,
                )
                self.assertEqual(result["row_count"], 12)
                self.assertTrue(result["complete"])

    # 验证拒绝时段错误的参考表。
    def test_reference_with_wrong_requested_period_is_rejected(self) -> None:
        with tempfile.TemporaryDirectory() as folder:
            report = Path(folder) / "dust-reference.xls"
            report.write_bytes(bytes.fromhex("D0CF11E0A1B11AE1"))
            with patch(
                "jingdezhen_air.storage.official_validators.read_xls_matrix",
                return_value=[["剔沙审核累计 2025-01-01 至 2025-08-27"]],
            ):
                with self.assertRaisesRegex(DailyOfficialValidationError, "统计区间不符"):
                    validate_dust_reference_export(
                        report, start_date=date(2025, 1, 1), end_date=date(2025, 8, 26),
                        structure_parser=parse_dust_accumulation,
                    )

    # 验证两种参考表按精确条件复用。
    def test_each_reference_type_is_reused_by_exact_request(self) -> None:
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            history = root / "history"
            history.mkdir()
            for source in (REAL_REFERENCE, REAL_MONTH_REFERENCE):
                shutil.copy2(source, history / source.name)
            calls = 0

            # 模拟参考表下载用于检查各自命中。
            def downloader(destination: Path) -> Path:
                nonlocal calls
                calls += 1
                raise AssertionError("existing exact reference should avoid download")

            for report_type, source, start in (
                ("prior_year_dust", REAL_REFERENCE, date(2025, 1, 1)),
                ("prior_month_dust", REAL_MONTH_REFERENCE, date(2025, 8, 1)),
            ):
                query = {
                    "report_type": report_type,
                    "start_date": start.isoformat(),
                    "end_date": "2025-08-27",
                    "verity_state": "1",
                    "ns_type": "2",
                    "report_path": "/Page/CityPollutantAnChangeNSD_Copy_2",
                }
                first, first_audit = acquire_official_report(
                    index_path=root / "private" / "index.json",
                    cache_root=root / "cache",
                    category="dust_reference",
                    query=query,
                    destination=root / "run1" / source.name,
                    validator=self._validator(start, date(2025, 8, 27)),
                    downloader=downloader,
                    historical_roots=[history],
                )
                second, second_audit = acquire_official_report(
                    index_path=root / "private" / "index.json",
                    cache_root=root / "cache",
                    category="dust_reference",
                    query=query,
                    destination=root / "run2" / source.name,
                    validator=self._validator(start, date(2025, 8, 27)),
                    downloader=downloader,
                )
                self.assertEqual(first_audit["status"], "reused_existing_archive")
                self.assertEqual(second_audit["status"], "reused_long_term_cache")
                self.assertEqual(first.read_bytes(), source.read_bytes())
                self.assertEqual(second.read_bytes(), source.read_bytes())
            self.assertEqual(calls, 0)

    # 验证截止日变化只触发一次新下载。
    def test_new_cutoff_downloads_once_then_reuses(self) -> None:
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            query = {
                "report_type": "prior_year_dust",
                "start_date": "2025-01-01",
                "end_date": "2025-08-26",
                "verity_state": "1",
                "ns_type": "2",
            }
            calls = 0

            # 记录不同截止日的取材次数。
            def downloader(destination: Path) -> Path:
                nonlocal calls
                calls += 1
                destination.parent.mkdir(parents=True, exist_ok=True)
                shutil.copy2(REAL_YEAR_REFERENCE_0826, destination)
                return destination

            arguments = {
                "index_path": root / "private" / "index.json",
                "cache_root": root / "cache",
                "category": "dust_reference",
                "query": query,
                "validator": self._validator(date(2025, 1, 1), date(2025, 8, 26)),
                "downloader": downloader,
            }
            _, first_audit = acquire_official_report(
                **arguments,
                destination=root / "run1" / REAL_YEAR_REFERENCE_0826.name,
            )
            _, second_audit = acquire_official_report(
                **arguments,
                destination=root / "run2" / REAL_YEAR_REFERENCE_0826.name,
            )
            self.assertEqual(calls, 1)
            self.assertEqual(first_audit["status"], "downloaded_and_cached")
            self.assertEqual(second_audit["status"], "reused_long_term_cache")


class DailyFlowLocalReuseIntegrationTests(unittest.TestCase):
    # 验证重复制图复用三类来源且保留各次归档。
    def test_repeated_daily_build_reuses_three_sources_and_keeps_run_archives(self) -> None:
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            history = root / "history"
            source_dir = history / "2026-08-28" / "old-run" / "下载数据"
            source_dir.mkdir(parents=True)
            for source in (
                REAL_REFERENCE,
                REAL_MONTH_REFERENCE,
                REAL_QC_0827,
                REAL_HOURLY_0828,
            ):
                shutil.copy2(source, source_dir / source.name)

            ledger_path = root / "private" / "city-ledger.json"
            ledger_path.parent.mkdir(parents=True)
            shutil.copy2(daily_charts.CITY_DAILY_LEDGER_PATH, ledger_path)
            station_payload = json.loads(REAL_STATIONS_0827.read_text(encoding="utf-8"))
            stations = station_payload["stations"]
            city_download_calls = 0

            # 向外层构建流程提供城市表和站点信息。
            def city_downloader(**_kwargs):
                nonlocal city_download_calls
                city_download_calls += 1
                return REAL_CITY_RAW_0827, stations

            # 若构建中意外调用报表下载则立即失败。
            def forbidden_report_download(**_kwargs):
                raise AssertionError("all three stage-1 report types should be local")

            excel_view = root / "city-ledger.xlsx"
            excel_view.write_bytes(b"test-view")
            hourly_excel_view = root / "station-hourly-ledger.xlsx"
            hourly_excel_view.write_bytes(b"test-view")
            patches = (
                patch("jingdezhen_air.workflows.daily_charts.CITY_DAILY_LEDGER_PATH", ledger_path),
                patch(
                    "jingdezhen_air.workflows.daily_charts.CITY_DAILY_MANUAL_OVERRIDES_PATH",
                    root / "private" / "manual-overrides.json",
                ),
                patch(
                    "jingdezhen_air.workflows.daily_charts.DAILY_QC_CORRECTIONS_PATH",
                    root / "private" / "corrections.json",
                ),
                patch(
                    "jingdezhen_air.workflows.daily_charts.DAILY_OFFICIAL_CACHE_INDEX_PATH",
                    root / "private" / "report-cache.json",
                ),
                patch(
                    "jingdezhen_air.workflows.daily_charts.FOUR_STATION_HOURLY_LEDGER_PATH",
                    root / "private" / "hourly-ledger.json",
                ),
                patch("jingdezhen_air.workflows.daily_charts.DAILY_LOCAL_CACHE_ROOT", root / "cache"),
                patch("jingdezhen_air.workflows.daily_charts.DAILY_MANUAL_IMPORT_ROOT", root / "manual"),
                patch("jingdezhen_air.workflows.daily_charts.OUTPUT_ROOT", history),
                patch("jingdezhen_air.workflows.daily_charts.download_city_daily_data", city_downloader),
                patch("jingdezhen_air.workflows.daily_charts.download_text_report", forbidden_report_download),
                patch(
                    "jingdezhen_air.workflows.daily_charts.import_excel_manual_overrides",
                    return_value={"status": "not_found", "overrides": []},
                ),
                patch(
                    "jingdezhen_air.workflows.daily_charts.export_city_daily_ledger_excel",
                    return_value=excel_view,
                ),
                patch(
                    "jingdezhen_air.workflows.daily_charts.import_excel_manual_quality_actions",
                    return_value={
                        "status": "workbook_not_created",
                        "changed": 0,
                        "active_actions": [],
                    },
                ),
                patch(
                    "jingdezhen_air.workflows.daily_charts.export_station_hourly_manual_workbook",
                    return_value=hourly_excel_view,
                ),
            )
            entered = []
            try:
                for context in patches:
                    entered.append(context)
                    context.start()
                payloads = []
                for index in (1, 2):
                    run_dir = root / f"run{index}"
                    run_dir.mkdir()
                    dates = daily_charts._calculate_daily_dates(
                        date(2026, 8, 27), policy_date=date(2026, 8, 28)
                    )
                    materials = prepare_daily_materials(
                        dates=dates, run_dir=run_dir,
                        login_state_path=root / "unused-state.json", show_browser=False)
                    payloads.append(
                        daily_charts._assemble_daily_payload(
                            dates=dates, materials=materials, run_dir=run_dir, allow_daily_qc_alerts=False)
                    )
                    download_dir = run_dir / "下载数据"
                    for source in (
                        REAL_REFERENCE,
                        REAL_MONTH_REFERENCE,
                        REAL_QC_0827,
                        REAL_HOURLY_0828,
                    ):
                        archived = download_dir / source.name
                        self.assertTrue(archived.is_file())
                        self.assertTrue(is_official_xls(archived))
                self.assertEqual(city_download_calls, 2)
                for key in ("year", "month", "daily", "hourly"):
                    self.assertEqual(payloads[0][key], payloads[1][key])
                self.assertEqual(
                    payloads[0]["jingdezhen_ganzhou_pm25_difference"],
                    payloads[1]["jingdezhen_ganzhou_pm25_difference"],
                )
                self.assertTrue(
                    all(
                        not item["downloaded"]
                        for item in payloads[1]["local_data_reuse"].values()
                    )
                )
            finally:
                for context in reversed(entered):
                    context.stop()


class DailyLedgerOnlyMaterialTests(unittest.TestCase):
    # 验证赣州八月二十六日修正生效且只审计一次。
    def test_august_26_ganzhou_correction_is_effective_and_audited_once(self) -> None:
        target = date(2026, 8, 28)
        correction_day = date(2026, 8, 26)
        ledger = load_city_ledger(daily_charts.CITY_DAILY_LEDGER_PATH)
        _reviewed_end, raw_start = daily_charts.current_year_daily_periods(
            target, policy_date=date(2026, 8, 29)
        )
        daily = materialize_city_ledger(
            ledger,
            cities=daily_charts.CITY_SET,
            start_date=date(2026, 1, 1),
            end_date=target,
            raw_start=raw_start,
        )
        self.assertEqual(daily["赣州市"][correction_day]["pm25"], 25.0)

        audit = daily_charts.apply_city_daily_quality_corrections(
            daily, target_date=target
        )
        self.assertEqual(daily["赣州市"][correction_day]["pm25"], 7.0)
        self.assertEqual(audit[0]["corrected_value"], 7)
        self.assertEqual(audit[0]["status"], "applied")
        self.assertIn("业务确认", audit[0]["reason"])

        prior = [
            {"city": city, "pm25_current": 20.0, "good_current": 90.0}
            for city in daily_charts.ALL_AREAS
        ]
        year_rows = daily_charts.build_accumulation_rows_from_daily(
            daily,
            prior,
            start_date=date(2026, 1, 1),
            end_date=target,
        )
        month_rows = daily_charts.build_accumulation_rows_from_daily(
            daily,
            prior,
            start_date=date(2026, 8, 1),
            end_date=target,
        )
        year_ganzhou = next(row for row in year_rows if row["city"] == "赣州市")
        month_ganzhou = next(row for row in month_rows if row["city"] == "赣州市")
        self.assertEqual(year_ganzhou["pm25_current"], 18.4)
        self.assertEqual(month_ganzhou["pm25_current"], 11.0)

    # 验证本地缺项合并报告。
    def test_all_missing_local_materials_are_reported_together(self) -> None:
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            with self.assertRaises(DailyLedgerOnlyError) as raised:
                load_ledger_only_materials(
                    target_date=date(2026, 8, 27),
                    year_start=date(2026, 1, 1),
                    raw_start=date(2026, 8, 1),
                    prior_year_start=date(2025, 1, 1),
                    prior_month_start=date(2025, 8, 1),
                    prior_target_date=date(2025, 8, 27),
                    project_dir=root,
                    city_ledger_path=root / "private" / "city.json",
                    corrections_path=root / "corrections.json",
                    overrides_path=root / "overrides.json",
                    report_cache_index_path=root / "report-cache.json",
                    hourly_ledger_path=root / "hourly.json",
                    cities=["景德镇市"],
                    stations=TARGET_STATIONS,
                    dust_structure_parser=parse_dust_accumulation,
                )
            message = str(raised.exception)
            self.assertIn("城市日值长期台账", message)
            self.assertIn("城市日值Excel人工有效值台账", message)
            self.assertIn("2025-01-01 至 2025-08-27 上年同期", message)
            self.assertIn("2025-08-01 至 2025-08-27 上年同月", message)
            self.assertIn("景德镇四国控站小时长期数据", message)

    # 验证纯台账模式使用共用统计计算。
    def test_ledger_only_builder_uses_shared_payload_calculation(self) -> None:
        target = date(2026, 8, 27)
        ledger = load_city_ledger(daily_charts.CITY_DAILY_LEDGER_PATH)
        reviewed_end, raw_start = daily_charts.current_year_daily_periods(
            target, policy_date=date(2026, 8, 28)
        )
        daily = materialize_city_ledger(
            ledger,
            cities=daily_charts.CITY_SET,
            start_date=date(2026, 1, 1),
            end_date=target,
            raw_start=raw_start,
        )
        hourly = parse_hourly(
            REAL_HOURLY_0828,
            start_date=target,
            end_date=date(2026, 8, 28),
        )
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            workbook = root / "ledger.xlsx"
            workbook.write_bytes(b"local-test")
            materials = {
                "daily": deepcopy(daily),
                "hourly": hourly,
                "prior_year_dust_path": REAL_REFERENCE,
                "prior_month_dust_path": REAL_MONTH_REFERENCE,
                "city_ledger_workbook": workbook,
                "station_hourly_manual_workbook": root / "station-hourly.xlsx",
                "excel_manual_import": {"status": "imported", "overrides": []},
                "offline_audit": {
                    "prior_year_dust": {"offline": True, "downloaded": False},
                    "prior_month_dust": {"offline": True, "downloaded": False},
                    "four_station_hourly": {"offline": True, "downloaded": False},
                },
            }
            with (
                patch(
                    "jingdezhen_air.workflows.daily_charts.load_ledger_only_materials",
                    return_value=materials,
                ),
                patch(
                    "jingdezhen_air.workflows.daily_charts.DAILY_QC_CORRECTIONS_PATH",
                    root / "corrections.json",
                ),
                patch(
                    "jingdezhen_air.workflows.daily_charts.CITY_DAILY_MANUAL_OVERRIDES_PATH",
                    root / "overrides.json",
                ),
                patch(
                    "jingdezhen_air.workflows.daily_charts.CITY_DAILY_LEDGER_PATH",
                    root / "city.json",
                ),
                patch(
                    "jingdezhen_air.workflows.daily_charts.FOUR_STATION_HOURLY_LEDGER_PATH",
                    root / "hourly.json",
                ),
            ):
                dates = daily_charts._calculate_daily_dates(target, policy_date=date(2026, 8, 28))
                materials = daily_charts.load_daily_materials(dates=dates, run_dir=root / "run")
                payload = daily_charts._assemble_daily_payload(
                    dates=dates, materials=materials, run_dir=root / "run")
                (root / "comparison").mkdir()
                comparison_materials = daily_charts.DailyMaterials(
                    city_daily_data=deepcopy(daily),
                    four_station_hourly_data=hourly,
                    prior_year_dust_path=REAL_REFERENCE,
                    prior_month_dust_path=REAL_MONTH_REFERENCE,
                    prior_year_dust_rows=parse_dust_accumulation(REAL_REFERENCE),
                    prior_month_dust_rows=parse_dust_accumulation(REAL_MONTH_REFERENCE),
                    station_hourly_qc_data=deepcopy(payload["station_hourly_quality_control"]),
                    excel_manual_import_data={"status": "imported", "overrides": []},
                    source_file_paths_dict={},
                    local_reuse_audit_dict={},
                    data_mode="comparison",
                )
                comparison = daily_charts._assemble_daily_payload(
                    dates=daily_charts._DailyDates(
                        target_date=target, decision_date=date(2026, 8, 28),
                        reviewed_end=reviewed_end, raw_start=raw_start),
                    materials=comparison_materials,
                    run_dir=root / "comparison",
                )
            for key in ("year", "month", "daily", "hourly"):
                self.assertEqual(payload[key], comparison[key])
            self.assertEqual(
                payload["jingdezhen_ganzhou_pm25_difference"],
                comparison["jingdezhen_ganzhou_pm25_difference"],
            )
            self.assertEqual(payload["data_mode"], "ledger_only_offline")

    # 验证编辑与恢复工作簿同步改变离线结果。
    def test_excel_edit_changes_offline_payload_and_restore_restores(self) -> None:
        target = date(2026, 8, 27)
        source_workbook = (
            PROJECT
            / "空气质量数据台账"
            / "2026"
            / "所有地市日数据更新台账_2026.xlsx"
        )
        original_hash = hashlib.sha256(source_workbook.read_bytes()).hexdigest()
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            workbook = root / source_workbook.name
            city_ledger_path = root / "city-ledger.json"
            corrections_path = root / "corrections.json"
            overrides_path = root / "overrides.json"
            report_index = root / "report-cache.json"
            cache_root = root / "cache"
            hourly_ledger_path = root / "hourly-ledger.json"
            shutil.copy2(source_workbook, workbook)
            shutil.copy2(
                daily_charts.CITY_DAILY_LEDGER_PATH,
                city_ledger_path,
            )
            shutil.copy2(PROJECT / "每日图表人工质控修正.json", corrections_path)

            for report_type, start, source in (
                ("prior_year_dust", date(2025, 1, 1), REAL_REFERENCE),
                ("prior_month_dust", date(2025, 8, 1), REAL_MONTH_REFERENCE),
            ):
                register_official_report(
                    index_path=report_index,
                    cache_root=cache_root,
                    category="dust_reference",
                    query=build_dust_reference_query(
                        report_type=report_type,
                        start_date=start,
                        end_date=date(2025, 8, 27),
                    ),
                    source_path=source,
                    validator=lambda path, requested_start=start: validate_dust_reference_export(
                        path,
                        start_date=requested_start,
                        end_date=date(2025, 8, 27),
                        structure_parser=parse_dust_accumulation,
                    ),
                    origin="test",
                )
            import_four_station_official_export(
                ledger_path=hourly_ledger_path,
                cache_root=cache_root,
                source_path=REAL_HOURLY_0828,
                expected_stations=TARGET_STATIONS,
                origin="test",
            )

            real_loader = load_ledger_only_materials

            # 向加载流程注入测试工作簿路径。
            def loader_with_test_workbook(**kwargs):
                return real_loader(
                    **kwargs,
                    city_workbook_path=workbook,
                    station_hourly_manual_workbook_path=(
                        root / "missing-station-hourly-manual.xlsx"
                    ),
                )

            forbidden = AssertionError("ledger-only attempted an online operation")

            # 按当前工作簿重建离线结果。
            def build(label: str) -> dict[str, object]:
                with (
                    patch(
                        "jingdezhen_air.workflows.daily_charts.load_ledger_only_materials",
                        side_effect=loader_with_test_workbook,
                    ),
                    patch(
                        "jingdezhen_air.workflows.daily_charts.CITY_DAILY_LEDGER_PATH",
                        city_ledger_path,
                    ),
                    patch(
                        "jingdezhen_air.workflows.daily_charts.DAILY_QC_CORRECTIONS_PATH",
                        corrections_path,
                    ),
                    patch(
                        "jingdezhen_air.workflows.daily_charts.CITY_DAILY_MANUAL_OVERRIDES_PATH",
                        overrides_path,
                    ),
                    patch(
                        "jingdezhen_air.workflows.daily_charts.DAILY_OFFICIAL_CACHE_INDEX_PATH",
                        report_index,
                    ),
                    patch(
                        "jingdezhen_air.workflows.daily_charts.FOUR_STATION_HOURLY_LEDGER_PATH",
                        hourly_ledger_path,
                    ),
                    patch(
                        "jingdezhen_air.workflows.daily_charts.download_text_report",
                        side_effect=forbidden,
                    ),
                    patch(
                        "jingdezhen_air.workflows.daily_charts.download_city_daily_data",
                        side_effect=forbidden,
                    ),
                    patch("jingdezhen_air.workflows.daily_charts.sync_playwright", side_effect=forbidden),
                ):
                    dates = daily_charts._calculate_daily_dates(target, policy_date=date(2026, 8, 28))
                    materials = daily_charts.load_daily_materials(dates=dates, run_dir=root / label)
                    return daily_charts._assemble_daily_payload(
                        dates=dates, materials=materials, run_dir=root / label)

            # 模拟人工更改指定工作簿单元格。
            def edit_workbook(value: float) -> None:
                node = (
                    Path.home()
                    / ".cache"
                    / "codex-runtimes"
                    / "codex-primary-runtime"
                    / "dependencies"
                    / "node"
                    / "bin"
                    / "node.exe"
                )
                completed = subprocess.run(
                    [
                        str(node),
                        str(
                            PROJECT
                            / "chart_runtime"
                            / "ledger_export_runtime"
                            / "stage2_test_edit_city_ledger.mjs"
                        ),
                        "edit",
                        str(workbook),
                        "赣州市",
                        target.isoformat(),
                        "有效PM2.5",
                        str(value),
                    ],
                    cwd=PROJECT,
                    capture_output=True,
                    text=True,
                    encoding="utf-8",
                    errors="replace",
                    check=False,
                )
                self.assertEqual(completed.returncode, 0, completed.stderr)

            # 读取本次结果的赣州 PM2.5 供前后对照。
            def ganzhou_pm25(payload: dict[str, object]) -> float:
                row = next(
                    item
                    for item in payload["daily"]["rows"]
                    if item["city"] == "赣州市"
                )
                return float(row["pm25"])

            baseline = build("baseline")
            edit_workbook(17)
            changed = build("changed")
            edit_workbook(14)
            restored = build("restored")

            self.assertEqual(ganzhou_pm25(baseline), 14.0)
            self.assertEqual(ganzhou_pm25(changed), 17.0)
            self.assertEqual(ganzhou_pm25(restored), 14.0)
            self.assertNotEqual(
                baseline["jingdezhen_ganzhou_pm25_difference"],
                changed["jingdezhen_ganzhou_pm25_difference"],
            )
            self.assertEqual(
                baseline["jingdezhen_ganzhou_pm25_difference"],
                restored["jingdezhen_ganzhou_pm25_difference"],
            )
            self.assertEqual(baseline["hourly"], changed["hourly"])
            self.assertEqual(baseline["hourly"], restored["hourly"])
            self.assertTrue(
                any(
                    item["city"] == "赣州市"
                    and item["date"] == target.isoformat()
                    and item["pollutant"] == "pm25"
                    and item["confirmed_value"] == 17
                    for item in changed["city_daily_excel_overrides"]
                )
            )
        self.assertEqual(
            hashlib.sha256(source_workbook.read_bytes()).hexdigest(), original_hash
        )


class HourlyLedgerConcurrentImportTests(unittest.TestCase):
    # 验证解析期间另一写入者提交的小时记录不丢失。
    def test_import_keeps_other_hours_committed_during_parse(self) -> None:
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            ledger = root / "hourly.json"
            first_report = root / "first.xls"
            second_report = root / "second.xls"
            first_report.write_bytes(b"first")
            second_report.write_bytes(b"second")
            station = TARGET_STATIONS[0]
            first_time = "2026-08-27T01:00:00"
            second_time = "2026-08-27T02:00:00"

            # 模拟解析途中另一个写入者更新台账。
            def parse(path, *, expected_stations):
                if path == first_report:
                    # 第一个任务还在解析时，另一个任务已经提交下一小时。
                    import_four_station_official_export(
                        ledger_path=ledger, cache_root=root / "cache", source_path=second_report,
                        expected_stations=[station], origin="test",
                    )
                return [{
                    "station": station,
                    "time": first_time if path == first_report else second_time,
                    "pollutants": {},
                }]

            with patch("jingdezhen_air.storage.station_hourly.parse_four_station_official_export", side_effect=parse):
                import_four_station_official_export(
                    ledger_path=ledger, cache_root=root / "cache", source_path=first_report,
                    expected_stations=[station], origin="test",
                )
            persisted = load_hourly_ledger(ledger)
            self.assertEqual(set(persisted["records"][station]), {first_time, second_time})
            self.assertEqual(len(persisted["official_exports"]), 2)


class OfficialReportCacheFallbackTests(unittest.TestCase):
    # 验证缓存仍能解析但指纹不符时拒绝复用。
    def test_changed_but_still_parseable_cache_requires_original_digest(self) -> None:
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            signature = bytes.fromhex("D0CF11E0A1B11AE1")
            source = root / "report.xls"
            source.write_bytes(signature + b"original")
            request = {
                "index_path": root / "index.json",
                "category": "dust_reference",
                "query": {"id": "digest"},
                "validator": is_official_xls,
            }
            entry = register_official_report(
                **request, cache_root=root / "cache", source_path=source, origin="test",
            )
            cached_path = Path(entry["cached_file"])
            cached_path.write_bytes(signature + b"another valid report")
            self.assertTrue(is_official_xls(cached_path))
            with self.assertRaisesRegex(OfficialReportCacheError, "精确请求"):
                get_cached_official_report(**request)
            destination, audit = acquire_official_report(
                **request, cache_root=root / "cache", destination=root / "run" / source.name,
                downloader=lambda path: source,
            )
            self.assertEqual(audit["status"], "downloaded_and_cached")
            self.assertEqual(destination.read_bytes(), source.read_bytes())
            self.assertEqual(cached_path.read_bytes(), source.read_bytes())

    # 验证损坏索引报错且保留原件。
    def test_malformed_index_is_reported_and_preserved(self) -> None:
        with tempfile.TemporaryDirectory() as folder:
            index_path = Path(folder) / "index.json"
            for malformed in ("[", "[]", '{"version": 1, "requests": {}, "change_history": {}}'):
                with self.subTest(malformed=malformed):
                    index_path.write_text(malformed, encoding="utf-8")
                    with self.assertRaisesRegex(OfficialReportCacheError, "索引"):
                        load_report_cache_index(index_path)
                    self.assertEqual(index_path.read_text(encoding="utf-8"), malformed)

    # 验证并发登记的两个请求都留在索引中。
    def test_parallel_registrations_keep_both_requests(self) -> None:
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            source = root / "report.xls"
            source.write_bytes(bytes.fromhex("D0CF11E0A1B11AE1"))
            index_path = root / "index.json"
            first_index_read = Event()
            first_can_save = Event()
            second_validated = Event()
            second_index_read = Event()

            # 替换索引读取以控制并发交错时机。
            def read_index(path: Path) -> dict:
                index = load_report_cache_index(path)
                if not first_index_read.is_set():
                    first_index_read.set()
                    if not first_can_save.wait(5):
                        self.fail("测试未允许第一个登记继续")
                else:
                    second_index_read.set()
                return index

            # 由并发任务按各自请求登记缓存。
            def register(request_id: int) -> dict:
                # 供登记流程校验测试文件。
                def validate(path: Path) -> bool:
                    if request_id == 2:
                        second_validated.set()
                    return True

                return register_official_report(
                    index_path=index_path, cache_root=root / "cache", category="dust_reference",
                    query={"id": request_id}, source_path=source, validator=validate, origin="test",
                )

            with patch("jingdezhen_air.storage.official_cache.load_report_cache_index", side_effect=read_index):
                with ThreadPoolExecutor(max_workers=2) as pool:
                    first = pool.submit(register, 1)
                    try:
                        self.assertTrue(first_index_read.wait(5))
                        second = pool.submit(register, 2)
                        self.assertTrue(second_validated.wait(5))
                        self.assertFalse(second_index_read.wait(0.4), "写锁内不得同时读取旧索引")
                    finally:
                        first_can_save.set()
                    first.result()
                    second.result()
            requests = load_report_cache_index(index_path)["requests"]
            self.assertEqual({entry["query"]["id"] for entry in requests.values()}, {1, 2})

    # 验证无效备用下载不能替换原有归档。
    def test_invalid_alternate_download_does_not_replace_existing_archive(self) -> None:
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            existing = root / "report.xls"
            existing.write_bytes(bytes.fromhex("D0CF11E0A1B11AE1") + b"existing")
            invalid = root / "invalid.xls"
            invalid.write_bytes(b"not an official file")
            original = existing.read_bytes()
            with self.assertRaisesRegex(OfficialReportCacheError, "BIFF8"):
                acquire_official_report(
                    index_path=root / "index.json", cache_root=root / "cache",
                    category="dust_reference", query={"id": "alternate-download"},
                    destination=existing, validator=is_official_xls, downloader=lambda path: invalid,
                )
            self.assertEqual(existing.read_bytes(), original)
            self.assertFalse((root / "index.json").exists())

    # 验证缓存校验抛出运行错误时重新下载。
    def test_acquire_falls_back_to_download_when_cached_validator_raises_runtime_error(
        self,
    ) -> None:
        signature = bytes.fromhex("D0CF11E0A1B11AE1")
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            index_path = root / "index.json"
            cache_root = root / "cache"
            query = {"id": "cached-runtime-error"}

            # 模拟只接受新下载件的校验器。
            def strict_for_fresh_only(path: Path) -> bool:
                if path.read_bytes().endswith(b"stale"):
                    raise RuntimeError("cached report failed domain validator")
                return True

            # Seed cache with a file that passes initial registration.
            # 为首次取材提供缓存种子。
            def seed_download(dest: Path) -> Path:
                dest.write_bytes(signature + b"stale")
                return dest

            acquire_official_report(
                index_path=index_path,
                cache_root=cache_root,
                category="dust_reference",
                query=query,
                destination=root / "seed" / "report.xls",
                validator=lambda path: True,
                downloader=seed_download,
            )

            calls = 0

            # 缓存失效后提供新下载件。
            def redownload(dest: Path) -> Path:
                nonlocal calls
                calls += 1
                dest.write_bytes(signature + b"fresh")
                return dest

            acquired, audit = acquire_official_report(
                index_path=index_path,
                cache_root=cache_root,
                category="dust_reference",
                query=query,
                destination=root / "run" / "report.xls",
                validator=strict_for_fresh_only,
                downloader=redownload,
            )
            self.assertEqual(calls, 1)
            self.assertEqual(audit["status"], "downloaded_and_cached")
            self.assertTrue(acquired.read_bytes().endswith(b"fresh"))

    # 验证历史文件校验失败时改走下载。
    def test_acquire_falls_back_to_download_when_historical_validator_raises_runtime_error(
        self,
    ) -> None:
        signature = bytes.fromhex("D0CF11E0A1B11AE1")
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            history_root = root / "history"
            (history_root / "2026-08-01").mkdir(parents=True)
            (history_root / "2026-08-01" / "report.xls").write_bytes(
                signature + b"stale"
            )

            # 拒绝旧归档，只放行新下载文件。
            def strict_for_fresh_only(path: Path) -> bool:
                if path.read_bytes().endswith(b"stale"):
                    raise RuntimeError("historical archive failed domain validator")
                return True

            calls = 0

            # 历史候选失败后模拟重新下载。
            def redownload(dest: Path) -> Path:
                nonlocal calls
                calls += 1
                dest.write_bytes(signature + b"fresh")
                return dest

            acquired, audit = acquire_official_report(
                index_path=root / "index.json",
                cache_root=root / "cache",
                category="dust_reference",
                query={"id": "history-runtime-error"},
                destination=root / "run" / "report.xls",
                validator=strict_for_fresh_only,
                downloader=redownload,
                historical_roots=[history_root],
            )
            self.assertEqual(calls, 1)
            self.assertEqual(audit["status"], "downloaded_and_cached")
            self.assertTrue(acquired.read_bytes().endswith(b"fresh"))

    # 验证重新下载修复损坏缓存并允许离线读取。
    def test_redownload_repairs_corrupted_cached_file_for_offline_reuse(self) -> None:
        signature = bytes.fromhex("D0CF11E0A1B11AE1")
        valid_bytes = signature + b"valid-official-report"
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            index_path = root / "index.json"
            cache_root = root / "cache"
            query = {"id": "repair-redownload"}

            # 按外层预期内容核验候选。
            def validate_exact(path: Path) -> bool:
                return path.read_bytes() == valid_bytes

            # 向重试流程提供有效报表。
            def download_valid(dest: Path) -> Path:
                dest.write_bytes(valid_bytes)
                return dest

            _, first_audit = acquire_official_report(
                index_path=index_path,
                cache_root=cache_root,
                category="dust_reference",
                query=query,
                destination=root / "run1" / "report.xls",
                validator=validate_exact,
                downloader=download_valid,
            )
            cached_path = Path(str(first_audit["cached_file"]))
            cached_path.write_bytes(signature + b"corrupted")

            acquired, repair_audit = acquire_official_report(
                index_path=index_path,
                cache_root=cache_root,
                category="dust_reference",
                query=query,
                destination=root / "run2" / "report.xls",
                validator=validate_exact,
                downloader=download_valid,
            )
            self.assertEqual(repair_audit["status"], "downloaded_and_cached")
            self.assertEqual(acquired.read_bytes(), valid_bytes)
            self.assertEqual(cached_path.read_bytes(), valid_bytes)

            offline_path, offline_audit = get_cached_official_report(
                index_path=index_path,
                category="dust_reference",
                query=query,
                validator=validate_exact,
            )
            self.assertTrue(offline_audit["offline"])
            self.assertEqual(offline_path.read_bytes(), valid_bytes)

    # 验证手工件或历史文件重新登记可修复缓存。
    def test_manual_and_historical_re_registration_repair_corrupted_cache(self) -> None:
        signature = bytes.fromhex("D0CF11E0A1B11AE1")
        valid_bytes = signature + b"valid-official-report"
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            index_path = root / "index.json"
            cache_root = root / "cache"
            query = {"id": "repair-manual-and-history"}

            # 对照本次预期原件检查候选内容。
            def validate_exact(path: Path) -> bool:
                return path.read_bytes() == valid_bytes

            _, seed_audit = acquire_official_report(
                index_path=index_path,
                cache_root=cache_root,
                category="dust_reference",
                query=query,
                destination=root / "seed" / "report.xls",
                validator=validate_exact,
                downloader=lambda dest: (dest.write_bytes(valid_bytes), dest)[1],
            )
            cached_path = Path(str(seed_audit["cached_file"]))

            # 1. 人工目录重新注册必须修复已损坏的缓存文件，而不是把坏缓存拷给目标
            cached_path.write_bytes(signature + b"bad")
            manual_dir = root / "manual"
            manual_dir.mkdir()
            (manual_dir / "report.xls").write_bytes(valid_bytes)
            manual_dest, manual_audit = acquire_official_report(
                index_path=index_path,
                cache_root=cache_root,
                category="dust_reference",
                query=query,
                destination=root / "run_manual" / "report.xls",
                validator=validate_exact,
                downloader=lambda dest: dest,
                manual_directory=manual_dir,
            )
            self.assertEqual(manual_audit["status"], "reused_manual_official_export")
            self.assertEqual(manual_dest.read_bytes(), valid_bytes)
            self.assertEqual(cached_path.read_bytes(), valid_bytes)

            # 2. 历史归档分支重新注册同样必须修复已损坏的缓存文件
            cached_path.write_bytes(signature + b"bad")
            history_dir = root / "history" / "2026-08-01"
            history_dir.mkdir(parents=True)
            (history_dir / "report.xls").write_bytes(valid_bytes)
            history_dest, history_audit = acquire_official_report(
                index_path=index_path,
                cache_root=cache_root,
                category="dust_reference",
                query=query,
                destination=root / "run_history" / "report.xls",
                validator=validate_exact,
                downloader=lambda dest: dest,
                historical_roots=[root / "history"],
            )
            self.assertEqual(history_audit["status"], "reused_existing_archive")
            self.assertEqual(history_dest.read_bytes(), valid_bytes)
            self.assertEqual(cached_path.read_bytes(), valid_bytes)

    # 验证缓存原路径登记不自覆盖且无残留。
    def test_register_same_cached_path_is_safe_and_leaves_no_temp_files(self) -> None:
        signature = bytes.fromhex("D0CF11E0A1B11AE1")
        valid_bytes = signature + b"valid-official-report"
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            index_path = root / "index.json"
            cache_root = root / "cache"
            source = root / "source" / "report.xls"
            source.parent.mkdir()
            source.write_bytes(valid_bytes)

            first_entry = register_official_report(
                index_path=index_path,
                cache_root=cache_root,
                category="dust_reference",
                query={"id": "same-path"},
                source_path=source,
                validator=lambda path: path.read_bytes() == valid_bytes,
                origin="automatic_download",
            )
            cached_path = Path(str(first_entry["cached_file"]))

            with patch("jingdezhen_air.storage.official_cache.shutil.copy2") as copy_report:
                second_entry = register_official_report(
                    index_path=index_path, cache_root=cache_root,
                    category="dust_reference", query={"id": "same-path"},
                    source_path=cached_path, validator=lambda path: path.read_bytes() == valid_bytes,
                    origin="automatic_download",
                )
                acquired_path, audit = acquire_official_report(
                    index_path=index_path, cache_root=cache_root,
                    category="dust_reference", query={"id": "same-path"},
                    destination=cached_path, validator=lambda path: path.read_bytes() == valid_bytes,
                    downloader=lambda path: self.fail("同路径缓存命中不应下载"),
                )
                copy_report.assert_not_called()
            self.assertEqual(second_entry["cached_file"], str(cached_path))
            self.assertEqual(acquired_path, cached_path)
            self.assertEqual(audit["status"], "reused_long_term_cache")
            self.assertEqual(cached_path.read_bytes(), valid_bytes)
            self.assertEqual(list(cache_root.rglob("*.xls")), [cached_path])
            self.assertEqual(list(cache_root.rglob("*.tmp")), [])

    # 验证官方 XLS 文件头判断的边界。
    def test_is_official_xls_boundaries(self) -> None:
        signature = bytes.fromhex("D0CF11E0A1B11AE1")
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            self.assertFalse(is_official_xls(root / "missing.xls"))
            self.assertFalse(is_official_xls(root))
            short_file = root / "short.xls"
            short_file.write_bytes(signature[:4])
            self.assertFalse(is_official_xls(short_file))
            wrong_file = root / "wrong.xls"
            wrong_file.write_bytes(b"PK\x03\x04test")
            self.assertFalse(is_official_xls(wrong_file))
            valid_file = root / "valid.xls"
            valid_file.write_bytes(signature + b"content")
            self.assertTrue(is_official_xls(valid_file))


if __name__ == "__main__":
    unittest.main()
