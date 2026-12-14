from __future__ import annotations

import unittest
import json
import shutil
from contextlib import ExitStack
from datetime import date, timedelta
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest.mock import patch

from openpyxl import Workbook, load_workbook
from official_report_cache import acquire_official_report, report_request_key

import briefing_launcher
import generate_weekly_charts as weekly_charts
from city_daily_ledger import load_ledger, merge_city_daily_source, save_ledger
from generate_daily_charts import TARGET_STATIONS
from generate_weekly_charts import (
    AIR_TEMPLATE,
    CITY_ORDER,
    JDZ_NOISE_SITES,
    MASTER_TEMPLATE,
    WeeklyChartError,
    _find_or_reuse_same_day_file,
    apply_weekly_city_effective_values,
    build_station_week_payload,
    extract_calendar_pollutant_values,
    calculate_noise_rates,
    build_county_comparison_cache_query,
    prepare_weekly_materials_and_build_payload,
    load_weekly_materials_and_build_payload,
    calculate_city_daily_ranks_and_weekly_means,
    main as weekly_main,
    parse_noise_query_rows,
    parse_county_comparison,
    parse_city_daily,
    parse_station_daily,
    prepare_city_daily_from_ledger,
    prepare_station_daily_from_ledger,
    build_prior_city_month_cache_query,
    validate_city_daily_range,
    validate_station_week_file,
    build_required_weekly_report_filenames,
    check_weekly_materials,
    check_and_write_weekly_material_status,
)


NOISE_TYPES = {
    "昌江区高新区": 6,
    "昌江区西郊街道": 4,
    "昌江区新枫街道": 5,
    "景兴大道": 7,
    "珠山区里村街道": 5,
    "珠山区新厂街道": 5,
    "珠山区新村街道": 4,
}


def complete_noise_rows(cutoff: date) -> list[dict[str, object]]:
    rows = []
    start = date(cutoff.year, 1, 1)
    for offset in range((cutoff - start).days + 1):
        day = start + timedelta(days=offset)
        for site in JDZ_NOISE_SITES:
            rows.append(
                {
                    "站点": site,
                    "时间": day.isoformat(),
                    "站点类型": NOISE_TYPES[site],
                    "Ln(dB)": 40.0,
                }
            )
    return rows


class WeeklyChartTests(unittest.TestCase):
    def test_existing_run_dir_reads_stage4_snapshots_without_network(self) -> None:
        project = Path(__file__).resolve().parents[1]
        baseline_run = (
            project / "每周图表归档" / "2026-08-24" / "20260824_080039"
        )
        baseline = load_weekly_materials_and_build_payload(date(2026, 8, 24), baseline_run)
        source_raw = baseline_run / "原始数据"
        city_raw = source_raw / "city_daily_weekly_current_calendar_raw_2026-08-01_2026-08-23.xls"
        city_reviewed = source_raw / "city_daily_weekly_current_calendar_reviewed_2026-07-27_2026-07-31.xls"
        station_official = source_raw / "四国控站日均原始_2026-08-17_2026-08-23.xls"
        with TemporaryDirectory() as temporary:
            run = Path(temporary) / "run"
            raw = run / "原始数据"
            raw.mkdir(parents=True)
            for name in (
                "city_daily_weekly_prior_full_month_reviewed_2025-08-01_2025-08-31.xls",
                "区县累计同比_原始_2026-01-01_2026-08-23.xls",
                "噪声日均值_审核_本年截至末两日前_2026-01-01至2026-08-21.xlsx",
                "噪声日均值_原始_本年末两日_2026-08-22至2026-08-23.xlsx",
            ):
                shutil.copy2(source_raw / name, raw / name)

            city_ledger = Path(temporary) / "city.json"
            ledger = load_ledger(city_ledger)
            merge_city_daily_source(
                ledger,
                parse_city_daily([city_reviewed]),
                source_kind="reviewed",
                source_file=city_reviewed,
            )
            merge_city_daily_source(
                ledger,
                parse_city_daily([city_raw]),
                source_kind="raw",
                source_file=city_raw,
            )
            save_ledger(city_ledger, ledger)
            prepared_daily, _, _ = prepare_city_daily_from_ledger(
                ledger_path=city_ledger,
                raw_dir=raw,
                reviewed_period=(date(2026, 7, 27), date(2026, 7, 31)),
                raw_period=(date(2026, 8, 1), date(2026, 8, 23)),
                downloader=lambda *_: self.fail("城市台账完整时不得下载"),
            )
            apply_weekly_city_effective_values(
                prepared_daily,
                raw_dir=raw,
                start_date=date(2026, 7, 27),
                target_date=date(2026, 8, 23),
                reviewed_period=(date(2026, 7, 27), date(2026, 7, 31)),
                raw_period=(date(2026, 8, 1), date(2026, 8, 23)),
                excel_manual_import={"status": "test", "overrides": []},
                corrections_path=Path(temporary) / "missing-corrections.json",
                overrides_path=Path(temporary) / "missing-overrides.json",
            )

            station_ledger = Path(temporary) / "station.json"
            def station_downloader(start: date, end: date, destination: Path) -> Path:
                shutil.copy2(station_official, destination)
                return destination
            prepare_station_daily_from_ledger(
                ledger_path=station_ledger,
                raw_dir=raw,
                start_date=date(2026, 8, 17),
                end_date=date(2026, 8, 23),
                downloader=station_downloader,
            )
            for item in raw.glob("四国控站日均原始_*.xls"):
                item.unlink()

            with (
                patch("generate_weekly_charts.sync_playwright", side_effect=AssertionError("network")),
                patch("generate_weekly_charts.download_city_daily_data", side_effect=AssertionError("download")),
                patch("generate_weekly_charts.download_text_report", side_effect=AssertionError("download")),
                patch("generate_weekly_charts.run_noise_download", side_effect=AssertionError("download")),
                patch("platform_access_lock.platform_access", side_effect=AssertionError("platform lock")),
            ):
                rebuilt = load_weekly_materials_and_build_payload(date(2026, 8, 24), run)
            for key in (
                "city_days", "city_means", "calendar", "station_days",
                "station_missing_records", "county_rows", "noise_rates",
                "noise_site_checks",
            ):
                self.assertEqual(rebuilt[key], baseline[key], key)
            statuses = check_weekly_materials(date(2026, 8, 24), run)
            self.assertTrue(all(valid for _, valid, _ in statuses))
            self.assertEqual(rebuilt["city_daily_local_reuse"]["status"], "existing_run_effective_snapshot")
            self.assertEqual(rebuilt["station_daily_local_reuse"]["status"], "existing_run_local_snapshot")

    def test_county_cumulative_official_export_uses_exact_cache(self) -> None:
        project = Path(__file__).resolve().parents[1]
        filename = "区县累计同比_原始_2026-01-01_2026-08-23.xls"
        official = (
            project
            / "每周图表归档"
            / "2026-08-24"
            / "20260824_080039"
            / "原始数据"
            / filename
        )
        with TemporaryDirectory() as temporary:
            root = Path(temporary)
            historical = root / "history" / "原始数据"
            historical.mkdir(parents=True)
            shutil.copy2(official, historical / filename)
            calls = 0

            def downloader(destination: Path) -> Path:
                nonlocal calls
                calls += 1
                shutil.copy2(official, destination)
                return destination

            query = build_county_comparison_cache_query(
                date(2026, 1, 1), date(2026, 8, 23)
            )
            validator = lambda path: bool(parse_county_comparison(path))
            first_path, first = acquire_official_report(
                index_path=root / "index.json",
                cache_root=root / "cache",
                category="weekly_county_cumulative_comparison",
                query=query,
                destination=root / "run1" / filename,
                validator=validator,
                downloader=downloader,
                historical_roots=[root / "history"],
            )
            second_path, second = acquire_official_report(
                index_path=root / "index.json",
                cache_root=root / "cache",
                category="weekly_county_cumulative_comparison",
                query=query,
                destination=root / "run2" / filename,
                validator=validator,
                downloader=downloader,
            )
            self.assertEqual(calls, 0)
            self.assertTrue(first_path.is_file() and second_path.is_file())
            self.assertEqual(first["status"], "reused_existing_archive")
            self.assertEqual(second["status"], "reused_long_term_cache")
            later = build_county_comparison_cache_query(
                date(2026, 1, 1), date(2026, 8, 30)
            )
            self.assertNotEqual(
                report_request_key("weekly_county_cumulative_comparison", query),
                report_request_key("weekly_county_cumulative_comparison", later),
            )
            source = (project / "generate_weekly_charts.py").read_text(encoding="utf-8")
            self.assertNotIn("from county_daily_ledger", source)
            self.assertIn("区县浓度及同比变化情况表", source)

    def test_prior_city_full_month_exact_cache_reuses_official_archive(self) -> None:
        project = Path(__file__).resolve().parents[1]
        filename = "city_daily_weekly_prior_full_month_reviewed_2025-08-01_2025-08-31.xls"
        official = (
            project
            / "每周图表归档"
            / "2026-08-24"
            / "20260824_080039"
            / "原始数据"
            / filename
        )
        with TemporaryDirectory() as temporary:
            root = Path(temporary)
            historical = root / "history" / "原始数据"
            historical.mkdir(parents=True)
            shutil.copy2(official, historical / filename)
            calls = 0

            def validator(path: Path) -> bool:
                validate_city_daily_range(
                    parse_city_daily([path]),
                    start_date=date(2025, 8, 1),
                    end_date=date(2025, 8, 31),
                )
                return True

            def downloader(destination: Path) -> Path:
                nonlocal calls
                calls += 1
                shutil.copy2(official, destination)
                return destination

            query = build_prior_city_month_cache_query(
                date(2025, 8, 1), date(2025, 8, 31)
            )
            first_path, first = acquire_official_report(
                index_path=root / "index.json",
                cache_root=root / "cache",
                category="weekly_prior_city_full_month_reviewed",
                query=query,
                destination=root / "run1" / filename,
                validator=validator,
                downloader=downloader,
                historical_roots=[root / "history"],
            )
            second_path, second = acquire_official_report(
                index_path=root / "index.json",
                cache_root=root / "cache",
                category="weekly_prior_city_full_month_reviewed",
                query=query,
                destination=root / "run2" / filename,
                validator=validator,
                downloader=downloader,
            )
            self.assertEqual(calls, 0)
            self.assertTrue(first_path.is_file() and second_path.is_file())
            self.assertEqual(first["status"], "reused_existing_archive")
            self.assertEqual(second["status"], "reused_long_term_cache")
            september = build_prior_city_month_cache_query(
                date(2025, 9, 1), date(2025, 9, 30)
            )
            self.assertNotEqual(
                report_request_key("weekly_prior_city_full_month_reviewed", query),
                report_request_key("weekly_prior_city_full_month_reviewed", september),
            )

    def test_city_source_ledger_matches_real_week_and_only_refills_missing_day(self) -> None:
        project = Path(__file__).resolve().parents[1]
        raw_source = (
            project
            / "每周图表归档"
            / "2026-08-24"
            / "20260824_080039"
            / "原始数据"
            / "city_daily_weekly_current_calendar_raw_2026-08-01_2026-08-23.xls"
        )
        reviewed_source = raw_source.with_name(
            "city_daily_weekly_current_calendar_reviewed_2026-07-27_2026-07-31.xls"
        )
        station_log = json.loads(
            raw_source.with_name("national_stations.json").read_text(encoding="utf-8")
        )["stations"]
        parsed_expected = parse_city_daily([reviewed_source, raw_source])
        expected = {city: parsed_expected[city] for city in CITY_ORDER}
        with TemporaryDirectory() as temporary:
            root = Path(temporary)
            raw_dir = root / "原始数据"
            raw_dir.mkdir()
            ledger_path = root / "city_daily.json"
            ledger = load_ledger(ledger_path)
            merge_city_daily_source(
                ledger,
                parse_city_daily([reviewed_source]),
                source_kind="reviewed",
                source_file=reviewed_source,
            )
            merge_city_daily_source(
                ledger,
                parse_city_daily([raw_source]),
                source_kind="raw",
                source_file=raw_source,
            )
            save_ledger(ledger_path, ledger)
            calls: list[tuple[str, date, date]] = []

            def downloader(kind: str, start: date, end: date):
                calls.append((kind, start, end))
                source = reviewed_source if kind == "reviewed" else raw_source
                destination = raw_dir / f"city_{kind}_{start}_{end}.xls"
                shutil.copy2(source, destination)
                return destination, station_log

            daily, stations, audit = prepare_city_daily_from_ledger(
                ledger_path=ledger_path,
                raw_dir=raw_dir,
                reviewed_period=(date(2026, 7, 27), date(2026, 7, 31)),
                raw_period=(date(2026, 8, 1), date(2026, 8, 23)),
                downloader=downloader,
            )
            self.assertEqual(daily, expected)
            self.assertEqual(calls, [])
            self.assertEqual(stations, [])
            self.assertFalse(audit["uses_excel_manual_effective"])
            self.assertFalse(audit["uses_json_manual_corrections"])

            ledger = json.loads(ledger_path.read_text(encoding="utf-8"))
            del ledger["records"][CITY_ORDER[0]]["2026-08-20"]["raw"]
            ledger_path.write_text(
                json.dumps(ledger, ensure_ascii=False, indent=2), encoding="utf-8"
            )
            repaired, stations, repaired_audit = prepare_city_daily_from_ledger(
                ledger_path=ledger_path,
                raw_dir=raw_dir,
                reviewed_period=(date(2026, 7, 27), date(2026, 7, 31)),
                raw_period=(date(2026, 8, 1), date(2026, 8, 23)),
                downloader=downloader,
            )
            self.assertEqual(repaired, expected)
            self.assertEqual(calls, [("raw", date(2026, 8, 20), date(2026, 8, 20))])
            self.assertEqual(stations, station_log)
            self.assertEqual(
                repaired_audit["missing_ranges"]["raw"],
                [["2026-08-20", "2026-08-20"]],
            )

    def test_weekly_city_effective_values_drive_calendar_daily_rank_and_week_mean(self) -> None:
        week_start = date(2026, 8, 17)
        cutoff = date(2026, 8, 23)
        daily = {
            city: {
                week_start + timedelta(days=index): {
                    "pm25": 10.0,
                    "o3": 80.0,
                    "aqi": 50.0,
                }
                for index in range(7)
            }
            for city in CITY_ORDER
        }
        with TemporaryDirectory() as temporary:
            root = Path(temporary)
            corrections = root / "corrections.json"
            overrides = root / "overrides.json"
            corrections.write_text(
                json.dumps(
                    {
                        "corrections": [
                            {
                                "date": "2026-08-20",
                                "city": "景德镇市",
                                "pollutant": "pm25",
                                "original_value": 10,
                                "corrected_value": 7,
                                "reason": "test correction",
                            },
                            {
                                "date": "2026-08-10",
                                "city": "景德镇市",
                                "pollutant": "pm25",
                                "original_value": 10,
                                "corrected_value": 6,
                                "reason": "outside weekly window",
                            },
                        ]
                    },
                    ensure_ascii=False,
                ),
                encoding="utf-8",
            )
            overrides.write_text(
                json.dumps(
                    {
                        "overrides": [
                            {
                                "date": "2026-08-21",
                                "city": "景德镇市",
                                "pollutant": "pm25",
                                "confirmed_value": 99,
                            },
                            {
                                "date": "2026-08-21",
                                "city": "景德镇市",
                                "pollutant": "o3",
                                "confirmed_value": 123,
                            },
                            {
                                "date": "2026-08-10",
                                "city": "景德镇市",
                                "pollutant": "pm25",
                                "confirmed_value": 6,
                            },
                        ]
                    },
                    ensure_ascii=False,
                ),
                encoding="utf-8",
            )
            snapshot, audit = apply_weekly_city_effective_values(
                daily,
                raw_dir=root,
                start_date=week_start,
                target_date=cutoff,
                reviewed_period=None,
                raw_period=(week_start, cutoff),
                excel_manual_import={"status": "test", "overrides": [1, 2, 3]},
                corrections_path=corrections,
                overrides_path=overrides,
            )

            calendar_pm25 = extract_calendar_pollutant_values(
                daily,
                year=2026,
                month=8,
                pollutant="pm25",
                include_leading_days=True,
            )
            calendar_o3 = extract_calendar_pollutant_values(
                daily,
                year=2026,
                month=8,
                pollutant="o3",
                include_leading_days=True,
            )
            city_days, city_means = calculate_city_daily_ranks_and_weekly_means(daily, week_start)
            target_mean = next(
                item["mean"] for item in city_means if item["city"] == "景德镇市"
            )

            self.assertEqual(calendar_pm25["2026-08-20"], 7.0)
            self.assertEqual(calendar_pm25["2026-08-21"], 99.0)
            self.assertEqual(calendar_o3["2026-08-21"], 123.0)
            self.assertEqual(city_days[4]["target"], 99.0)
            self.assertEqual(city_days[4]["target_rank"], 11)
            self.assertAlmostEqual(target_mean, (10 * 5 + 7 + 99) / 7)
            self.assertEqual(audit["applied_correction_count"], 1)
            self.assertEqual(audit["applied_excel_override_count"], 2)
            selected, rebuilt, effective = weekly_charts._read_local_city_snapshot(
                root,
                reviewed_period=None,
                raw_period=(week_start, cutoff),
                week_start=week_start,
            )
            self.assertEqual(selected, snapshot)
            self.assertTrue(effective)
            self.assertEqual(rebuilt, daily)

    def test_station_daily_ledger_reuses_full_week_and_only_refills_missing_day(self) -> None:
        project = Path(__file__).resolve().parents[1]
        official = (
            project
            / "每周图表归档"
            / "2026-08-24"
            / "20260824_080039"
            / "原始数据"
            / "四国控站日均原始_2026-08-17_2026-08-23.xls"
        )
        self.assertTrue(official.is_file(), "真实四站官方日均归档缺失")
        expected = parse_station_daily(official)
        with TemporaryDirectory() as temporary:
            root = Path(temporary)
            raw = root / "原始数据"
            raw.mkdir()
            ledger_path = root / "station_daily.json"
            calls: list[tuple[date, date]] = []

            def downloader(start: date, end: date, destination: Path) -> Path:
                calls.append((start, end))
                shutil.copy2(official, destination)
                return destination

            first, first_audit = prepare_station_daily_from_ledger(
                ledger_path=ledger_path,
                raw_dir=raw,
                start_date=date(2026, 8, 17),
                end_date=date(2026, 8, 23),
                downloader=downloader,
            )
            self.assertEqual(calls, [(date(2026, 8, 17), date(2026, 8, 23))])
            self.assertEqual(first, expected)
            self.assertEqual(first_audit["status"], "downloaded_missing_ranges")
            second, second_audit = prepare_station_daily_from_ledger(
                ledger_path=ledger_path,
                raw_dir=raw,
                start_date=date(2026, 8, 17),
                end_date=date(2026, 8, 23),
                downloader=downloader,
            )
            self.assertEqual(second, expected)
            self.assertEqual(len(calls), 1)
            self.assertEqual(second_audit["status"], "reused_long_term_ledger")

            ledger = json.loads(ledger_path.read_text(encoding="utf-8"))
            for station in TARGET_STATIONS:
                del ledger["records"][station]["2026-08-20"]
            ledger_path.write_text(
                json.dumps(ledger, ensure_ascii=False, indent=2), encoding="utf-8"
            )
            third, third_audit = prepare_station_daily_from_ledger(
                ledger_path=ledger_path,
                raw_dir=raw,
                start_date=date(2026, 8, 17),
                end_date=date(2026, 8, 23),
                downloader=downloader,
            )
            self.assertEqual(third, expected)
            self.assertEqual(calls[-1], (date(2026, 8, 20), date(2026, 8, 20)))
            self.assertEqual(
                third_audit["missing_ranges"], [["2026-08-20", "2026-08-20"]]
            )

    def test_station_daily_ledger_imports_existing_official_archive_before_download(self) -> None:
        project = Path(__file__).resolve().parents[1]
        filename = "四国控站日均原始_2026-08-17_2026-08-23.xls"
        official = (
            project
            / "每周图表归档"
            / "2026-08-24"
            / "20260824_080039"
            / "原始数据"
            / filename
        )
        expected = parse_station_daily(official)
        with TemporaryDirectory() as temporary:
            root = Path(temporary)
            history = root / "history" / "原始数据"
            history.mkdir(parents=True)
            shutil.copy2(official, history / filename)
            raw = root / "run" / "原始数据"
            raw.mkdir(parents=True)

            rows, audit = prepare_station_daily_from_ledger(
                ledger_path=root / "station_daily.json",
                raw_dir=raw,
                start_date=date(2026, 8, 17),
                end_date=date(2026, 8, 23),
                downloader=lambda *_: self.fail("已有官方历史归档时不得下载"),
                historical_roots=[root / "history"],
            )

            self.assertEqual(rows, expected)
            self.assertEqual(audit["status"], "reused_long_term_ledger")
            self.assertEqual(audit["downloaded_files"], [])
            self.assertEqual(len(audit["historical_imports"]), 1)

    def test_stage4_normal_local_first_matches_real_week_and_repeat_avoids_air_downloads(self) -> None:
        project = Path(__file__).resolve().parents[1]
        baseline_run = (
            project / "每周图表归档" / "2026-08-24" / "20260824_080039"
        )
        baseline = load_weekly_materials_and_build_payload(date(2026, 8, 24), baseline_run)
        source_raw = baseline_run / "原始数据"
        city_reviewed = source_raw / "city_daily_weekly_current_calendar_reviewed_2026-07-27_2026-07-31.xls"
        city_raw = source_raw / "city_daily_weekly_current_calendar_raw_2026-08-01_2026-08-23.xls"
        noise_names = (
            "噪声日均值_审核_本年截至末两日前_2026-01-01至2026-08-21.xlsx",
            "噪声日均值_原始_本年末两日_2026-08-22至2026-08-23.xlsx",
        )

        with TemporaryDirectory() as temporary:
            root = Path(temporary)
            city_ledger = root / "city.json"
            ledger = load_ledger(city_ledger)
            merge_city_daily_source(
                ledger,
                parse_city_daily([city_reviewed]),
                source_kind="reviewed",
                source_file=city_reviewed,
            )
            merge_city_daily_source(
                ledger,
                parse_city_daily([city_raw]),
                source_kind="raw",
                source_file=city_raw,
            )
            save_ledger(city_ledger, ledger)
            noise_downloads = 0

            def local_noise(cutoff: date, run_dir: Path):
                nonlocal noise_downloads
                noise_downloads += 1
                raw = run_dir / "原始数据"
                raw.mkdir(parents=True, exist_ok=True)
                paths = []
                for name in noise_names:
                    destination = raw / name
                    shutil.copy2(source_raw / name, destination)
                    paths.append(destination)
                return paths, raw

            with (
                patch.object(weekly_charts, "CITY_DAILY_LEDGER_PATH", city_ledger),
                patch.object(weekly_charts, "STATION_DAILY_LEDGER_PATH", root / "station.json"),
                patch.object(weekly_charts, "WEEKLY_OFFICIAL_CACHE_INDEX_PATH", root / "cache-index.json"),
                patch.object(weekly_charts, "WEEKLY_LOCAL_CACHE_ROOT", root / "cache"),
                patch.object(
                    weekly_charts,
                    "import_excel_manual_overrides",
                    return_value={"status": "test", "overrides": []},
                ),
                patch.object(
                    weekly_charts,
                    "export_city_daily_excel_view",
                    return_value=root / "city-ledger.xlsx",
                ),
                patch.object(weekly_charts, "export_station_daily_workbook", return_value=None),
                patch.object(weekly_charts, "run_noise_download", side_effect=local_noise),
                patch.object(weekly_charts, "download_city_daily_data", side_effect=AssertionError("city download")),
                patch.object(weekly_charts, "download_text_report", side_effect=AssertionError("report download")),
                patch.object(weekly_charts, "load_county_comparison_stations", side_effect=AssertionError("station list download")),
                patch.object(weekly_charts, "sync_playwright", side_effect=AssertionError("Playwright")),
            ):
                first = prepare_weekly_materials_and_build_payload(
                    date(2026, 8, 24), root / "runs" / "run1", Path("unused"), False
                )
                second = prepare_weekly_materials_and_build_payload(
                    date(2026, 8, 24), root / "runs" / "run2", Path("unused"), False
                )

            for key in (
                "city_days", "city_means", "calendar", "station_days",
                "station_missing_records", "county_rows", "noise_rates",
                "noise_site_checks",
            ):
                self.assertEqual(first[key], baseline[key], key)
                self.assertEqual(second[key], baseline[key], key)
            self.assertEqual(second["city_daily_local_reuse"]["status"], "reused_long_term_ledger")
            self.assertEqual(second["station_daily_local_reuse"]["status"], "reused_long_term_ledger")
            self.assertEqual(second["prior_city_month_cache"]["status"], "reused_long_term_cache")
            self.assertEqual(second["county_official_cache"]["status"], "reused_long_term_cache")
            self.assertEqual(noise_downloads, 1)

    def test_stage4_next_week_only_requests_new_city_and_station_dates(self) -> None:
        with TemporaryDirectory() as temporary:
            root = Path(temporary)
            city_ledger = root / "city.json"
            ledger = load_ledger(city_ledger)
            reviewed_days = [date(2026, 7, 27) + timedelta(days=index) for index in range(5)]
            raw_days = [date(2026, 8, 1) + timedelta(days=index) for index in range(29)]

            def city_rows(days: list[date]) -> dict[str, dict[date, dict[str, float]]]:
                return {
                    city: {
                        day: {"pm25": 10.0, "o3": 80.0, "aqi": 50.0}
                        for day in days
                    }
                    for city in CITY_ORDER
                }

            seed_file = Path(__file__).resolve().parents[1] / "每周图表归档" / "2026-08-24" / "20260824_080039" / "原始数据" / "city_daily_weekly_current_calendar_raw_2026-08-01_2026-08-23.xls"
            merge_city_daily_source(
                ledger,
                city_rows(reviewed_days),
                source_kind="reviewed",
                source_file=seed_file,
            )
            merge_city_daily_source(
                ledger,
                city_rows(raw_days),
                source_kind="raw",
                source_file=seed_file,
            )
            save_ledger(city_ledger, ledger)
            city_calls: list[tuple[str, date, date]] = []

            def city_downloader(kind: str, start: date, end: date):
                city_calls.append((kind, start, end))
                destination = root / f"city-{kind}-{start}-{end}.xls"
                shutil.copy2(seed_file, destination)
                return destination, []

            new_city_day = city_rows([date(2026, 8, 30)])
            (root / "city-run").mkdir()
            with patch("generate_weekly_charts.parse_city_daily", return_value=new_city_day):
                prepare_city_daily_from_ledger(
                    ledger_path=city_ledger,
                    raw_dir=root / "city-run",
                    reviewed_period=(date(2026, 7, 27), date(2026, 7, 31)),
                    raw_period=(date(2026, 8, 1), date(2026, 8, 30)),
                    downloader=city_downloader,
                )
            self.assertEqual(city_calls, [("raw", date(2026, 8, 30), date(2026, 8, 30))])

            station_ledger = root / "station.json"
            station_raw = root / "station-run"
            station_raw.mkdir()
            station_calls: list[tuple[date, date]] = []

            def station_downloader(start: date, end: date, destination: Path) -> Path:
                station_calls.append((start, end))
                shutil.copy2(seed_file, destination)
                return destination

            first_station_rows = {
                station: {
                    date(2026, 8, 24) + timedelta(days=index): 10.0
                    for index in range(6)
                }
                for station in TARGET_STATIONS
            }
            with patch("generate_weekly_charts.parse_station_daily", return_value=first_station_rows):
                prepare_station_daily_from_ledger(
                    ledger_path=station_ledger,
                    raw_dir=station_raw,
                    start_date=date(2026, 8, 24),
                    end_date=date(2026, 8, 29),
                    downloader=station_downloader,
                )
            station_calls.clear()
            final_station_rows = {
                station: {date(2026, 8, 30): 11.0}
                for station in TARGET_STATIONS
            }
            with patch("generate_weekly_charts.parse_station_daily", return_value=final_station_rows):
                prepare_station_daily_from_ledger(
                    ledger_path=station_ledger,
                    raw_dir=station_raw,
                    start_date=date(2026, 8, 24),
                    end_date=date(2026, 8, 30),
                    downloader=station_downloader,
                )
            self.assertEqual(station_calls, [(date(2026, 8, 30), date(2026, 8, 30))])

    def test_weekly_station_daily_source_never_uses_hourly_ledger(self) -> None:
        source = (Path(__file__).resolve().parents[1] / "generate_weekly_charts.py").read_text(
            encoding="utf-8"
        )
        self.assertNotIn("from station_hourly_ledger", source)
        self.assertIn("materialize_station_daily", source)

    def test_weekly_air_charts_use_the_unified_formal_air_template(self) -> None:
        self.assertEqual(AIR_TEMPLATE.name, "空气质量模板-hbk.xlsx")

    def test_formal_calendar_template_covers_august_to_december(self) -> None:
        workbook = load_workbook(MASTER_TEMPLATE, read_only=False, data_only=False)
        try:
            self.assertTrue(
                {f"{month}月" for month in range(8, 13)}.issubset(
                    set(workbook.sheetnames)
                )
            )
            august = workbook["8月"]
            self.assertEqual(august["E13"].value, "2025年8月PM2.5日历图")
            self.assertEqual(august["M13"].value, "2026年8月PM2.5日历图")
            self.assertEqual(august["E29"].value, "2025年8月O3日历图")
            self.assertEqual(august["M29"].value, "2026年8月O3日历图")
            merged = {str(item) for item in august.merged_cells.ranges}
            self.assertIn("F26:K27", merged)
            self.assertIn("O42:S43", merged)
        finally:
            workbook.close()

    def test_calendar_o3_summary_uses_inclusive_p90(self) -> None:
        script = (
            Path(__file__).resolve().parents[1]
            / "chart_runtime"
            / "update_weekly_excel_native.ps1"
        ).read_text(encoding="utf-8")
        self.assertIn("function Get-PercentileInc", script)
        self.assertIn('$Pollutant -eq "O3"', script)
        self.assertIn(
            "Get-PercentileInc -Values $monthValues.ToArray() -Probability 0.9",
            script,
        )
        self.assertIn(
            "$averageCell.Value2 = [math]::Round($summaryValue, 1)", script
        )

    def test_calendar_hides_previous_month_and_supports_one_row_layout(self) -> None:
        script = (
            Path(__file__).resolve().parents[1]
            / "chart_runtime"
            / "update_weekly_excel_native.ps1"
        ).read_text(encoding="utf-8")
        workbook_function = script.split("function Write-CalendarWorkbook", 1)[1].split(
            "function Write-NoiseRawData", 1
        )[0]
        self.assertNotIn('($layout.CurrentPm25.Row + 3) "PM2.5" $true', workbook_function)
        self.assertNotIn('($layout.CurrentO3.Row + 3) "O3" $true', workbook_function)
        self.assertIn("$panelPositions = @(", workbook_function)
        self.assertIn("Measure-Object -Maximum", workbook_function)
        self.assertNotIn("上下两组PM2.5、O3", script)

    def test_calendar_titles_keep_formal_template_typography(self) -> None:
        script = (
            Path(__file__).resolve().parents[1]
            / "chart_runtime"
            / "update_weekly_excel_native.ps1"
        ).read_text(encoding="utf-8")
        title_function = script.split("function Set-CalendarTitleCell", 1)[1].split(
            "function Set-CalendarDateCell", 1
        )[0]
        self.assertIn('$Cell.Font.Name = "方正小标宋简体"', title_function)
        self.assertIn("$Cell.Font.Size = 16", title_function)
        self.assertIn("$Cell.Font.Bold = $true", title_function)
        self.assertIn('$pollutantRun.Font.Name = "Times New Roman"', title_function)
        self.assertIn("$pollutantRun.Font.Bold = $true", title_function)
        self.assertIn('$prefixRun.Font.Name = "方正小标宋简体"', title_function)
        self.assertIn("$prefixRun.Font.Bold = $true", title_function)
        self.assertIn('$suffixRun.Font.Name = "方正小标宋简体"', title_function)
        self.assertIn("$suffixRun.Font.Bold = $true", title_function)

    def test_native_weekly_charts_export_at_template_object_size(self) -> None:
        runtime_dir = Path(__file__).resolve().parents[1] / "chart_runtime"
        script = (
            runtime_dir / "update_weekly_excel_native.ps1"
        ).read_text(encoding="utf-8")
        shared = (runtime_dir / "native_chart_export.ps1").read_text(encoding="utf-8")
        wps_range = (runtime_dir / "export_wps_range_picture.ps1").read_text(
            encoding="utf-8"
        )
        daily = (runtime_dir / "update_excel_native.ps1").read_text(encoding="utf-8")
        self.assertIn('. (Join-Path $PSScriptRoot "native_chart_export.ps1")', script)
        self.assertIn('. (Join-Path $PSScriptRoot "native_chart_export.ps1")', daily)
        self.assertNotIn("function Export-ChartPng", script)
        self.assertNotIn("function Export-NativeChart {", daily)
        self.assertIn("function Export-NativeChartObjectPng", shared)
        self.assertIn("function Export-NativeChartsFromFinalWorkbook", shared)
        self.assertIn("function Export-NativeRangePicturePng", shared)
        self.assertIn("function Export-NativeRangePicturePngFromFinalWorkbook", shared)
        self.assertIn("New-Object -ComObject Ket.Application", shared)
        self.assertIn('$chartObject.Chart.Export($OutputPath, "PNG")', shared)
        self.assertNotIn("$chartObject.Width =", shared)
        self.assertNotIn("$chartObject.Height =", shared)
        self.assertNotIn("$chartObject.Left =", shared)
        self.assertNotIn("$chartObject.Top =", shared)
        self.assertNotIn("SeriesCollection", shared)
        self.assertNotIn("NewSeries", script)
        save_index = script.index("$airWorkbook.Save()")
        reopen_index = script.index('$excel.Workbooks.Open($airOutput, 0, $true)')
        range_export_index = script.index("Export-AirWeeklyRangePictures $airWorkbook $runDir")
        native_export_index = script.index("Export-AirWeeklyNativeCharts $airOutput $runDir")
        self.assertLess(save_index, reopen_index)
        self.assertLess(reopen_index, range_export_index)
        self.assertLess(range_export_index, native_export_index)
        calendar_save_index = script.index("$masterWorkbook.Save()")
        calendar_close_index = script.index("$masterWorkbook.Close($true)")
        calendar_manifest_index = script.index('"日历图WPS导出.json"')
        self.assertLess(calendar_save_index, calendar_close_index)
        self.assertLess(calendar_close_index, calendar_manifest_index)
        self.assertIn('$script:CalendarExportAddress = $exportAddress', script)
        self.assertIn("calendarExportManifest", script)
        self.assertIn("Export-NativeRangePicturePngFromFinalWorkbook", wps_range)
        entry = (Path(__file__).resolve().parents[1] / "generate_weekly_charts.py").read_text(
            encoding="utf-8"
        )
        self.assertIn("WPS_RANGE_EXPORTER", entry)
        self.assertIn("def wps_export_powershell_executable", entry)
        self.assertEqual(entry.count("wps_export_powershell_executable(),"), 1)
        self.assertIn("New-Object -ComObject Excel.Application", script)
        self.assertIn("New-Object -ComObject Excel.Application", daily)
        self.assertIn('run_dir / "日历图WPS导出.json"', entry)
        self.assertIn("--- 独立WPS日历图导出 ---", entry)
        self.assertIn('"A_BEFORE_SAVE"', script)
        self.assertIn('"B_AFTER_SAVE"', script)
        self.assertIn('"C_REOPEN_FINAL_XLSX"', script)
        self.assertIn("InvertColor=", script)

    def test_county_title_updates_only_dynamic_year_characters(self) -> None:
        script = (
            Path(__file__).resolve().parents[1]
            / "chart_runtime"
            / "update_weekly_excel_native.ps1"
        ).read_text(encoding="utf-8")
        county_function = script.split("function Write-CountyWeeklyTable", 1)[1].split(
            "function Export-AirWeeklyRangePictures", 1
        )[0]
        self.assertIn('$yearCharacters = $titleCell.Characters(1, 4)', county_function)
        self.assertIn('$yearCharacters.Text = $yearText', county_function)
        self.assertNotIn('$sheet.Range("B6").Value2', county_function)
        self.assertNotIn('$sheet.Range("B12").Value2', county_function)

    def test_weekly_comparison_source_is_high_to_low_for_template_bar_order(self) -> None:
        week_start = date(2026, 8, 3)
        means = {
            "南昌市": 20.0,
            "景德镇市": 16.0,
            "萍乡市": 12.0,
            "九江市": 18.0,
            "新余市": 14.0,
            "鹰潭市": 17.0,
            "赣州市": 19.0,
            "吉安市": 16.0,
            "宜春市": 10.0,
            "抚州市": 12.0,
            "上饶市": 21.0,
        }
        self.assertEqual(set(means), set(CITY_ORDER))
        daily = {
            city: {
                week_start + timedelta(days=offset): {"pm25": value}
                for offset in range(7)
            }
            for city, value in means.items()
        }

        _, result = calculate_city_daily_ranks_and_weekly_means(
            daily, week_start
        )

        self.assertEqual(
            [item["mean"] for item in result],
            sorted((item["mean"] for item in result), reverse=True),
        )
        tied_16 = [item["city"] for item in result if item["mean"] == 16.0]
        tied_12 = [item["city"] for item in result if item["mean"] == 12.0]
        self.assertEqual(tied_16, ["吉安市", "景德镇市"])
        self.assertEqual(tied_12, ["抚州市", "萍乡市"])

    def test_weekly_comparison_point_colors_follow_template_cities(self) -> None:
        script = (
            Path(__file__).resolve().parents[1]
            / "chart_runtime"
            / "update_weekly_excel_native.ps1"
        ).read_text(encoding="utf-8")
        city_function = script.split("function Write-CityWeeklyCharts", 1)[1].split(
            "function Write-StationWeeklyCharts", 1
        )[0]
        self.assertIn("$pointStylesByCity", city_function)
        self.assertIn("$comparisonSeries.XValues", city_function)
        self.assertIn("$point.Format.Fill.ForeColor.RGB", city_function)
        self.assertNotIn("ED7D31", city_function)
        self.assertNotIn("70AD47", city_function)

    def test_weekly_rank_chart_keeps_template_linked_number_formats(self) -> None:
        script = (
            Path(__file__).resolve().parents[1]
            / "chart_runtime"
            / "update_weekly_excel_native.ps1"
        ).read_text(encoding="utf-8")
        city_function = script.split("function Write-CityWeeklyCharts", 1)[1].split(
            "function Write-StationWeeklyCharts", 1
        )[0]
        self.assertNotIn('$sheet.Range("B7:B13").NumberFormat', city_function)
        self.assertNotIn('$sheet.Range("C7:O14").NumberFormat', city_function)

    def test_preparation_status_identifies_only_missing_county_material(self) -> None:
        report_date = date(2026, 8, 9)
        with TemporaryDirectory() as temporary:
            run_dir = Path(temporary) / "20260809_120000"
            raw_dir = run_dir / "原始数据"
            raw_dir.mkdir(parents=True)
            ole_header = bytes.fromhex("D0CF11E0A1B11AE1")
            for _, filename in build_required_weekly_report_filenames(report_date):
                (raw_dir / filename).write_bytes(ole_header + b"0" * 1_100)
            county_file = next(raw_dir.glob("区县累计同比_原始_*.xls"))
            county_file.unlink()

            with (
                patch(
                    "generate_weekly_charts.parse_city_daily",
                    return_value={"景德镇市": {date(2026, 8, 1): {"pm25": 1.0}}},
                ),
                patch("generate_weekly_charts.calculate_city_daily_ranks_and_weekly_means"),
                patch("generate_weekly_charts.validate_station_week_file"),
                patch("generate_weekly_charts.parse_county_comparison"),
                patch("generate_weekly_charts.noise_file_has_coverage", return_value=True),
            ):
                statuses = check_weekly_materials(report_date, run_dir)
                complete = check_and_write_weekly_material_status(report_date, run_dir)

            self.assertFalse(complete)
            self.assertEqual(
                [label for label, valid, _ in statuses if not valid],
                ["区县累计同比"],
            )
            status_text = (run_dir / "每周七图数据准备情况.txt").read_text(
                encoding="utf-8"
            )
            self.assertIn("[×] 区县累计同比", status_text)
            self.assertIn("本次成功文件已保留，下次只补缺失项", status_text)

    def test_prepare_failure_keeps_downloads_and_never_generates(self) -> None:
        report_date = date(2026, 8, 9)
        with TemporaryDirectory() as temporary:
            output_root = Path(temporary) / "archive"

            def fail_after_first_file(*args, **kwargs):
                run_dir = args[1]
                raw_dir = run_dir / "原始数据"
                raw_dir.mkdir(parents=True, exist_ok=True)
                saved = raw_dir / "already-downloaded.xls"
                saved.write_bytes(bytes.fromhex("D0CF11E0A1B11AE1") + b"0" * 1_100)
                raise WeeklyChartError("区县累计同比下载失败")

            with (
                patch(
                    "generate_weekly_charts.prepare_weekly_materials_and_build_payload",
                    side_effect=fail_after_first_file,
                ),
                patch("generate_weekly_charts.generate_weekly_outputs") as generate,
                patch("generate_weekly_charts.open_output_directory") as opener,
            ):
                result = weekly_main(
                    [
                        "--report-date",
                        report_date.isoformat(),
                        "--output-root",
                        str(output_root),
                        "--download-only",
                    ]
                )

            run_dir = next((output_root / report_date.isoformat()).iterdir())
            self.assertEqual(result, 3)
            self.assertTrue((run_dir / "原始数据" / "already-downloaded.xls").is_file())
            self.assertTrue((run_dir / "数据准备失败.txt").is_file())
            self.assertFalse((run_dir / "生成失败.txt").exists())
            generate.assert_not_called()
            opener.assert_not_called()

    def test_existing_run_generation_is_explicitly_offline(self) -> None:
        report_date = date(2026, 8, 9)
        with TemporaryDirectory() as temporary:
            run_dir = Path(temporary) / "20260809_120000"
            (run_dir / "原始数据").mkdir(parents=True)
            payload = {
                "week_start": "2026-07-27",
                "cutoff": "2026-08-02",
            }
            with (
                patch(
                    "generate_weekly_charts.load_weekly_materials_and_build_payload",
                    return_value=payload,
                ) as prepare_local,
                patch("generate_weekly_charts.prepare_weekly_materials_and_build_payload") as prepare_online,
                patch("generate_weekly_charts.generate_weekly_outputs") as generate,
                patch("generate_weekly_charts.open_output_directory") as opener,
            ):
                result = weekly_main(
                    [
                        "--report-date",
                        report_date.isoformat(),
                        "--existing-run-dir",
                        str(run_dir),
                    ]
                )

            self.assertEqual(result, 0)
            prepare_local.assert_called_once_with(report_date, run_dir.resolve())
            prepare_online.assert_not_called()
            generate.assert_called_once()
            opener.assert_called_once_with(run_dir.resolve())

    def test_weekly_download_only_success_does_not_open_directory(self) -> None:
        report_date = date(2026, 8, 9)
        with TemporaryDirectory() as temporary:
            with (
                patch("generate_weekly_charts.open_output_directory") as opener,
                patch("generate_weekly_charts.prepare_weekly_materials_and_build_payload") as prepare_online,
                patch("generate_weekly_charts.load_weekly_materials_and_build_payload") as prepare_local,
                patch("generate_weekly_charts.generate_weekly_outputs") as generate,
            ):
                result = weekly_main(
                    [
                        "--report-date",
                        report_date.isoformat(),
                        "--output-root",
                        temporary,
                        "--sample",
                        "--download-only",
                    ]
                )

            run_dir = next((Path(temporary) / report_date.isoformat()).iterdir())
            payload = json.loads((run_dir / "每周图表数据台账.json").read_text(encoding="utf-8"))
            self.assertTrue(payload["sample"])
            self.assertTrue((run_dir / "数据准备完成.txt").is_file())
            self.assertTrue((run_dir / "仅下载完成.txt").is_file())

        self.assertEqual(result, 0)
        prepare_online.assert_not_called()
        prepare_local.assert_not_called()
        generate.assert_not_called()
        opener.assert_not_called()

    def test_online_entry_prepares_before_generating_or_leaving_completion_markers(self) -> None:
        report_date = date(2026, 8, 9)
        for download_only in (False, True):
            with self.subTest(download_only=download_only), TemporaryDirectory() as folder:
                root = Path(folder).resolve()
                state = root / "test-state.json"
                output_root = root / "archive"
                arguments = [
                    "--report-date", report_date.isoformat(), "--output-root", str(output_root),
                    "--state", str(state), "--show-browser", "--quiet",
                ]
                if download_only:
                    arguments.append("--download-only")
                with (
                    patch.object(weekly_charts, "prepare_weekly_materials_and_build_payload", return_value={
                        "week_start": "2026-07-27", "cutoff": "2026-08-02",
                    }) as prepare,
                    patch.object(weekly_charts, "load_weekly_materials_and_build_payload") as load,
                    patch.object(weekly_charts, "check_and_write_weekly_material_status", return_value=True) as check,
                    patch.object(weekly_charts, "generate_weekly_outputs") as generate,
                    patch.object(weekly_charts, "open_output_directory") as open_directory,
                ):
                    self.assertEqual(weekly_main(arguments), 0)
                run_dir = next((output_root / report_date.isoformat()).iterdir())
                prepare.assert_called_once_with(report_date, run_dir, state, True)
                load.assert_not_called()
                self.assertEqual((run_dir / "数据准备完成.txt").is_file(), download_only)
                self.assertEqual((run_dir / "仅下载完成.txt").is_file(), download_only)
                if download_only:
                    check.assert_called_once_with(report_date, run_dir)
                    generate.assert_not_called()
                    open_directory.assert_not_called()
                else:
                    check.assert_not_called()
                    generate.assert_called_once_with(run_dir, run_dir / "每周图表数据台账.json")
                    open_directory.assert_called_once_with(run_dir)

    def test_menu_function_10_prepares_then_runs_offline_phase(self) -> None:
        report_date = date.today()
        with TemporaryDirectory() as temporary:
            project = Path(temporary)
            run_dir = (
                project
                / "每周图表归档"
                / report_date.isoformat()
                / "20260809_120000"
            )
            calls: list[tuple[str, ...]] = []

            def fake_run_python(*arguments: str) -> int:
                calls.append(arguments)
                if "--download-only" in arguments:
                    (run_dir / "原始数据").mkdir(parents=True)
                    (run_dir / "数据准备完成.txt").write_text(
                        "完成\n", encoding="utf-8"
                    )
                return 0

            with (
                patch.object(briefing_launcher, "PROJECT", project),
                patch.object(
                    briefing_launcher, "run_python", side_effect=fake_run_python
                ),
                patch.object(briefing_launcher, "pause"),
                patch("builtins.input", return_value="1"),
            ):
                result = briefing_launcher.prepare_weekly_data_and_offer_generation()

            self.assertEqual(result, 0)
            self.assertEqual(len(calls), 2)
            self.assertIn("--download-only", calls[0])
            self.assertIn("--existing-run-dir", calls[1])
            self.assertNotIn("--show-browser", calls[1])

    def test_menu_function_10_can_save_prepared_data_without_generation(self) -> None:
        report_date = date.today()
        with TemporaryDirectory() as temporary:
            project = Path(temporary)
            run_dir = (
                project
                / "每周图表归档"
                / report_date.isoformat()
                / "20260809_120000"
            )

            def fake_prepare(*arguments: str) -> int:
                (run_dir / "原始数据").mkdir(parents=True)
                (run_dir / "数据准备完成.txt").write_text(
                    "完成\n", encoding="utf-8"
                )
                return 0

            with (
                patch.object(briefing_launcher, "PROJECT", project),
                patch.object(
                    briefing_launcher, "run_python", side_effect=fake_prepare
                ) as runner,
                patch.object(briefing_launcher, "pause"),
                patch("builtins.input", return_value="2"),
            ):
                result = briefing_launcher.prepare_weekly_data_and_offer_generation()

            self.assertEqual(result, 0)
            self.assertEqual(runner.call_count, 1)

    def test_calendar_month_start_uses_one_raw_file(self) -> None:
        filenames = [name for _, name in build_required_weekly_report_filenames(date(2026, 9, 7))]
        self.assertIn(
            "city_daily_weekly_current_calendar_raw_2026-08-31_2026-09-06.xls",
            filenames,
        )
        self.assertFalse(
            any("current_calendar_reviewed" in name for name in filenames)
        )

    def test_calendar_after_day_eight_splits_previous_month_as_reviewed(self) -> None:
        filenames = [name for _, name in build_required_weekly_report_filenames(date(2026, 9, 14))]
        self.assertIn(
            "city_daily_weekly_current_calendar_reviewed_2026-08-31_2026-08-31.xls",
            filenames,
        )
        self.assertIn(
            "city_daily_weekly_current_calendar_raw_2026-09-01_2026-09-13.xls",
            filenames,
        )

    def test_cache_reuse_skips_newer_file_with_wrong_contents(self) -> None:
        with TemporaryDirectory() as temporary:
            day_dir = Path(temporary) / "2026-08-03"
            good = day_dir / "20260803_100000" / "原始数据" / "station.xls"
            bad = day_dir / "20260803_110000" / "原始数据" / "station.xls"
            target_run = day_dir / "20260803_120000"
            good.parent.mkdir(parents=True)
            bad.parent.mkdir(parents=True)
            ole_header = bytes.fromhex("D0CF11E0A1B11AE1")
            good.write_bytes(ole_header + b"0" * 1_000 + b"GOOD")
            bad.write_bytes(ole_header + b"0" * 1_000 + b"BAD")

            def read_good(path: Path) -> bytes | bool:
                content = path.read_bytes()
                return content if content.endswith(b"GOOD") else False

            reused, content = _find_or_reuse_same_day_file(
                target_run,
                "station.xls",
                read_good,
            )

            self.assertEqual(
                reused,
                target_run / "原始数据" / "station.xls",
            )
            self.assertTrue(reused.read_bytes().endswith(b"GOOD"))
            self.assertEqual(content, good.read_bytes())
            # 有效的本期材料优先，本次读取直接采用本期期次中的副本。
            chosen, seen_path = _find_or_reuse_same_day_file(target_run, "station.xls", lambda path: path)
            self.assertEqual((chosen, seen_path), (reused, reused))

    def test_calendar_values_can_include_previous_month_tail(self) -> None:
        daily = {
            "景德镇市": {
                date(2026, 7, 26): {"pm25": 26.0},
                date(2026, 7, 27): {"pm25": 27.0},
                date(2026, 7, 31): {"pm25": 31.0},
                date(2026, 8, 1): {"pm25": 8.0},
                date(2026, 8, 2): {"pm25": 9.0},
            }
        }

        result = extract_calendar_pollutant_values(
            daily,
            year=2026,
            month=8,
            pollutant="pm25",
            include_leading_days=True,
        )

        self.assertNotIn("2026-07-26", result)
        self.assertEqual(result["2026-07-27"], 27.0)
        self.assertEqual(result["2026-07-31"], 31.0)
        self.assertEqual(result["2026-08-01"], 8.0)

    def test_single_station_gaps_are_preserved_instead_of_aborting(self) -> None:
        week_start = date(2026, 7, 20)
        rows = {
            station: {
                week_start + timedelta(days=index): float(10 + index)
                for index in range(7)
            }
            for station in TARGET_STATIONS
        }
        for day_index in (3, 4, 5):
            rows["兽医站"].pop(week_start + timedelta(days=day_index))

        station_days, missing = build_station_week_payload(rows, week_start)

        self.assertEqual(len(station_days), 7)
        self.assertIsNone(station_days[3]["values"]["兽医站"])
        self.assertEqual(len(missing), 3)

    def test_all_stations_missing_on_same_day_still_aborts(self) -> None:
        week_start = date(2026, 7, 20)
        rows = {
            station: {
                week_start + timedelta(days=index): float(10 + index)
                for index in range(7)
                if index != 3
            }
            for station in TARGET_STATIONS
        }

        with self.assertRaisesRegex(WeeklyChartError, "四个国控站均无有效"):
            build_station_week_payload(rows, week_start)

    def test_station_file_validator_checks_downloaded_contents(self) -> None:
        week_start = date(2026, 7, 20)
        parsed = {
            station: {
                week_start + timedelta(days=index): float(index)
                for index in range(7)
            }
            for station in TARGET_STATIONS
        }
        with patch("generate_weekly_charts.parse_station_daily", return_value=parsed):
            self.assertTrue(validate_station_week_file(Path("station.xls"), week_start))

    def test_noise_parser_reads_true_xlsx_and_keeps_flagged_ln(self) -> None:
        with TemporaryDirectory() as temporary:
            path = Path(temporary) / "station-report.xlsx"
            workbook = Workbook()
            sheet = workbook.active
            sheet.append(
                ["城市", "区县", "站点", "站点类型", "唯一编码", "数据时间", "Ln(dB)"]
            )
            sheet.append(
                [
                    "景德镇市",
                    "昌江区",
                    "昌江区西郊街道",
                    "1类功能区",
                    "360202310012",
                    "2026-01-01 00:00:00",
                    "49(R)",
                ]
            )
            workbook.save(path)
            workbook.close()

            rows = parse_noise_query_rows(path, "审核")

            self.assertEqual(len(rows), 1)
            self.assertEqual(rows[0]["站点类型"], 4)
            self.assertEqual(rows[0]["Ln(dB)"], 49.0)

    def test_noise_rates_stop_when_cutoff_day_is_missing(self) -> None:
        cutoff = date(2026, 1, 3)
        rows = [row for row in complete_noise_rows(cutoff) if row["时间"] != "2026-01-03"]

        with self.assertRaisesRegex(WeeklyChartError, "2026-01-03"):
            calculate_noise_rates(rows, cutoff=cutoff)

    def test_noise_rates_exclude_one_missing_site_day_from_denominator(self) -> None:
        cutoff = date(2026, 1, 3)
        rows = [
            row
            for row in complete_noise_rows(cutoff)
            if not (
                row["时间"] == "2026-01-02"
                and row["站点"] == "昌江区西郊街道"
            )
        ]

        rates, checks = calculate_noise_rates(rows, cutoff=cutoff)

        west = checks["昌江区西郊街道"]
        self.assertEqual(west["缺测天数"], 1)
        self.assertEqual(west["缺测日期"], ["2026-01-02"])
        self.assertEqual(west["计算分母天数"], 2)
        self.assertEqual(west["记录天数"], 2)
        self.assertAlmostEqual(rates["昌江区"], 100.0)

    def test_noise_rates_stop_when_two_sites_are_missing_on_one_day(self) -> None:
        cutoff = date(2026, 1, 3)
        missing_sites = {"昌江区西郊街道", "昌江区新枫街道"}
        rows = [
            row
            for row in complete_noise_rows(cutoff)
            if not (row["时间"] == "2026-01-02" and row["站点"] in missing_sites)
        ]

        with self.assertRaisesRegex(WeeklyChartError, "2026-01-02"):
            calculate_noise_rates(rows, cutoff=cutoff)

    def test_noise_rates_use_calendar_days_like_original_excel(self) -> None:
        cutoff = date(2026, 1, 3)
        rows = complete_noise_rows(cutoff)
        for row in rows:
            if row["站点"] == "昌江区高新区" and row["时间"] == "2026-01-01":
                row["Ln(dB)"] = "56(R)"
            if row["站点"] == "昌江区高新区" and row["时间"] == "2026-01-02":
                row["Ln(dB)"] = "—"

        rates, checks = calculate_noise_rates(rows, cutoff=cutoff)

        self.assertAlmostEqual(rates["高新区"], 2 / 3 * 100)
        self.assertEqual(checks["昌江区高新区"]["累计日历天数"], 3)
        self.assertEqual(checks["昌江区高新区"]["有效天数"], 2)
        self.assertEqual(checks["昌江区高新区"]["无效值天数"], 1)
        self.assertEqual(checks["昌江区高新区"]["不达标天数"], 1)


class SnapshotSelectionTests(unittest.TestCase):
    report_date = date(2026, 8, 24)
    week_start = date(2026, 8, 17)
    reviewed_period = (date(2026, 7, 27), date(2026, 7, 31))
    raw_period = (date(2026, 8, 1), date(2026, 8, 23))

    def _city_snapshot(self, effective: bool) -> dict:
        start = self.reviewed_period[0]
        return {
            "data_type": (
                "weekly_city_daily_effective"
                if effective else "weekly_city_daily_raw_reviewed_source_layers"
            ),
            "reviewed_period": [day.isoformat() for day in self.reviewed_period],
            "raw_period": [day.isoformat() for day in self.raw_period],
            "effective_or_manual_values_applied": effective,
            "records": {
                city: {
                    (start + timedelta(days=offset)).isoformat(): {
                        "pm25": 99.0 if effective and city == "景德镇市" else 12.0,
                        "o3": None,
                        "aqi": 60.0,
                    }
                    for offset in range((self.raw_period[1] - start).days + 1)
                }
                for city in CITY_ORDER
            },
        }

    def _write_city_excel_materials(self, raw_dir: Path) -> list[Path]:
        paths = []
        for _, filename in build_required_weekly_report_filenames(self.report_date):
            if "current_calendar_" in filename:
                path = raw_dir / filename
                path.write_bytes(bytes.fromhex("D0CF11E0A1B11AE1") + b"0" * 1_100)
                paths.append(path)
        return paths

    def _city_status(self, run_dir: Path) -> list[tuple[str, bool, Path]]:
        return [
            item for item in check_weekly_materials(self.report_date, run_dir)
            if item[0].startswith("城市日均")
        ]

    def _read_offline_city(self, run_dir: Path):
        result = weekly_charts._load_current_city_daily(
            calendar_raw=self.raw_period,
            calendar_reviewed=self.reviewed_period,
            run_dir=run_dir,
            week_start=self.week_start,
        )
        return result.data, result.audit

    def test_city_snapshot_priority_preserves_offline_values_and_audit(self) -> None:
        with TemporaryDirectory() as folder:
            run_dir = Path(folder) / "run"
            raw = run_dir / "原始数据"
            raw.mkdir(parents=True)
            effective = raw / "本年城市日值有效值台账快照.json"
            source = raw / "本年城市日值来源层台账快照.json"
            source.write_text(json.dumps(self._city_snapshot(False)), encoding="utf-8")
            effective.write_text(json.dumps(self._city_snapshot(True)), encoding="utf-8")
            self._write_city_excel_materials(raw)

            with patch.object(weekly_charts, "parse_city_daily") as parse_excel:
                for selected, status, path_field, value in (
                    (effective, "existing_run_effective_snapshot", "effective_snapshot_file", 99.0),
                    (source, "existing_run_local_snapshot", "snapshot_file", 12.0),
                ):
                    with self.subTest(snapshot=selected.name):
                        self.assertEqual(
                            [(ok, path) for _, ok, path in self._city_status(run_dir)],
                            [(True, selected), (True, selected)],
                        )
                        daily, audit = self._read_offline_city(run_dir)
                        self.assertEqual(
                            daily["景德镇市"][self.week_start],
                            {"pm25": value, "o3": None, "aqi": 60.0},
                        )
                        self.assertIn(self.reviewed_period[0], daily["景德镇市"])
                        is_effective = selected == effective
                        self.assertEqual(audit, {
                            "status": status,
                            path_field: str(selected.resolve()),
                            "uses_excel_manual_effective": is_effective,
                            "uses_json_manual_corrections": is_effective,
                        })
                        if is_effective:
                            effective.unlink()
                parse_excel.assert_not_called()

    def test_damaged_city_snapshot_blocks_excel_in_check_and_offline(self) -> None:
        valid = self._city_snapshot(True)
        missing_day = self._city_snapshot(True)
        del missing_day["records"]["景德镇市"][self.week_start.isoformat()]
        missing_pm25 = self._city_snapshot(True)
        missing_pm25["records"]["景德镇市"][self.week_start.isoformat()]["pm25"] = None
        cases = (
            ("有效值", "{", "Expecting"),
            ("来源层", "{", "Expecting"),
            ("有效值", json.dumps({**valid, "effective_or_manual_values_applied": False}), "口径不符"),
            ("有效值", json.dumps({**valid, "raw_period": []}), "口径不符"),
            ("有效值", json.dumps({key: val for key, val in valid.items() if key != "records"}), "records"),
            ("有效值", json.dumps(missing_day), "缺少"),
            ("有效值", json.dumps(missing_pm25), "PM2.5"),
        )
        for kind, content, reason in cases:
            with self.subTest(kind=kind, reason=reason), TemporaryDirectory() as folder:
                run_dir = Path(folder) / "run"
                raw = run_dir / "原始数据"
                raw.mkdir(parents=True)
                source = raw / "本年城市日值来源层台账快照.json"
                source.write_text(json.dumps(self._city_snapshot(False)), encoding="utf-8")
                broken = raw / f"本年城市日值{kind}台账快照.json"
                broken.write_text(content, encoding="utf-8")
                self._write_city_excel_materials(raw)
                with patch.object(weekly_charts, "parse_city_daily") as parse_excel:
                    statuses = self._city_status(run_dir)
                    self.assertEqual([(ok, path) for _, ok, path in statuses], [(False, broken)] * 2)
                    for label, _, _ in statuses:
                        self.assertIn(broken.name, label)
                        self.assertIn(reason, label)
                    with self.assertRaisesRegex(WeeklyChartError, reason) as raised:
                        load_weekly_materials_and_build_payload(self.report_date, run_dir)
                    self.assertIn(broken.name, str(raised.exception))
                    parse_excel.assert_not_called()

    def test_city_snapshot_rejects_out_of_period_and_invalid_values(self) -> None:
        for kind, day, field, value in (
            ("有效值", "2026-08-24", "o3", 999),
            ("来源层", "2026-07-26", "pm25", 11),
            ("有效值", "2026-08-12", "o3", "bad"),
            ("来源层", "2026-08-17", "pm25", "NaN"),
            ("有效值", "2026-07-27", "o3", float("inf")),
            ("有效值", "2026-08-23", "pm25", True),
        ):
            with self.subTest(day=day, field=field), TemporaryDirectory() as folder:
                run = Path(folder)
                raw = run / "原始数据"
                raw.mkdir()
                snapshot = self._city_snapshot(kind == "有效值")
                snapshot["records"]["景德镇市"].setdefault(day, {})[field] = value
                path = raw / f"本年城市日值{kind}台账快照.json"
                path.write_text(json.dumps(snapshot), encoding="utf-8")
                statuses = self._city_status(run)
                self.assertEqual([(ok, p) for _, ok, p in statuses], [(False, path)] * 2)
                with self.assertRaisesRegex(WeeklyChartError, day):
                    load_weekly_materials_and_build_payload(self.report_date, run)

    def test_station_snapshot_failure_blocks_excel_until_snapshot_is_absent(self) -> None:
        with TemporaryDirectory() as folder:
            run = Path(folder)
            raw = run / "原始数据"
            raw.mkdir()
            cutoff = self.raw_period[1]
            period = f"{self.week_start}_{cutoff}"
            snapshot = raw / f"四国控站官方日均台账快照_{period}.json"
            excel = raw / f"四国控站日均原始_{period}.xls"
            excel.write_bytes(bytes.fromhex("D0CF11E0A1B11AE1") + b"0" * 1100)
            rows = {
                station: {self.week_start + timedelta(days=i): 20.0 for i in range(7)}
                for station in TARGET_STATIONS
            }
            rows[TARGET_STATIONS[0]][self.week_start] = None

            def station_status():
                return next(item for item in check_weekly_materials(self.report_date, run)
                            if item[0].startswith("四国控站"))

            def load_stations():
                return weekly_charts._load_weekly_station_daily(
                    cutoff=cutoff, run_dir=run, week_start=self.week_start,
                )

            with patch.object(weekly_charts, "parse_station_daily", return_value=rows) as parse:
                for content in ("{}", "{", "[]"):
                    with self.subTest(content=content):
                        snapshot.write_text(content, encoding="utf-8")
                        label, ok, path = station_status()
                        self.assertFalse(ok)
                        self.assertEqual(path, snapshot)
                        self.assertIn(snapshot.name, label)
                        with self.assertRaisesRegex(WeeklyChartError, snapshot.name):
                            load_stations()
                        self.assertEqual(snapshot.read_text(encoding="utf-8"), content)
                parse.assert_not_called()
                snapshot.unlink()
                self.assertEqual(station_status()[1:], (True, excel))
                self.assertEqual(load_stations().data, rows)

    def test_station_snapshot_rejects_nonfinite_and_boolean_observations(self) -> None:
        cutoff = self.raw_period[1]
        with TemporaryDirectory() as folder:
            run = Path(folder)
            raw = run / "原始数据"
            raw.mkdir()
            snapshot = raw / f"四国控站官方日均台账快照_{self.week_start}_{cutoff}.json"
            excel = raw / f"四国控站日均原始_{self.week_start}_{cutoff}.xls"
            excel.write_bytes(bytes.fromhex("D0CF11E0A1B11AE1") + b"0" * 1100)
            records = {
                station: {
                    (self.week_start + timedelta(days=index)).isoformat(): 20.0
                    for index in range(7)
                }
                for station in TARGET_STATIONS
            }
            payload = {
                "data_type": "platform_official_station_pm25_daily_raw",
                "start_date": self.week_start.isoformat(),
                "end_date": cutoff.isoformat(),
                "records": records,
            }
            with patch.object(weekly_charts, "parse_station_daily") as parse:
                for invalid in ("NaN", "Infinity", True):
                    with self.subTest(invalid=invalid):
                        records[TARGET_STATIONS[0]][self.week_start.isoformat()] = invalid
                        snapshot.write_text(json.dumps(payload), encoding="utf-8")
                        status = next(item for item in check_weekly_materials(self.report_date, run)
                                      if item[0].startswith("四国控站"))
                        self.assertEqual(status[1:], (False, snapshot))
                        with self.assertRaisesRegex(WeeklyChartError, "有效数值"):
                            weekly_charts._load_weekly_station_daily(
                                cutoff=cutoff, run_dir=run, week_start=self.week_start,
                            )
                parse.assert_not_called()

    def test_missing_city_snapshots_use_excel_without_changing_same_day_policy(self) -> None:
        with TemporaryDirectory() as folder:
            root = Path(folder)
            run_dir = root / "20260824_120000"
            raw = run_dir / "原始数据"
            raw.mkdir(parents=True)
            reviewed, raw_file = self._write_city_excel_materials(raw)
            ledger = root / "city_ledger.json"
            ledger.write_bytes(b"ledger contents")
            previous_raw = root / "20260824_110000" / "原始数据"
            previous_raw.mkdir(parents=True)
            matrix_header = ["城市", "日期", "PM2.5", "O3", "AQI"]
            reviewed_matrix = [matrix_header, ["景德镇市", "2026-07-27", 30, 40, 50]]
            raw_matrix = [matrix_header] + [
                [city, (self.week_start + timedelta(days=offset)).isoformat(), 25, 40, 50]
                for city in CITY_ORDER
                for offset in range(7)
            ]

            def read_matrix(path):
                return reviewed_matrix if path.name == reviewed.name else raw_matrix

            with (
                patch("generate_daily_charts.read_xls_matrix", side_effect=read_matrix),
                patch.object(weekly_charts, "CITY_DAILY_LEDGER_PATH", ledger),
                patch.object(weekly_charts, "save_city_daily_ledger") as save_ledger,
            ):
                first = self._city_status(run_dir)
                self.assertEqual([(ok, path) for _, ok, path in first], [
                    (True, reviewed), (True, raw_file),
                ])
                # 检查仍只读本期目录，离线生成仍可复制同日旧材料。
                raw_file.rename(previous_raw / raw_file.name)
                before = {
                    path: (path.read_bytes(), path.stat().st_mtime_ns)
                    for path in root.rglob("*") if path.is_file()
                }
                self.assertEqual(
                    [(ok, path) for _, ok, path in self._city_status(run_dir)],
                    [(True, reviewed), (False, raw_file)],
                )
                after = {
                    path: (path.read_bytes(), path.stat().st_mtime_ns)
                    for path in root.rglob("*") if path.is_file()
                }
                self.assertEqual(after, before)

                daily, audit = self._read_offline_city(run_dir)
                self.assertEqual(daily["景德镇市"][self.week_start]["pm25"], 25.0)
                self.assertEqual(daily["景德镇市"][self.reviewed_period[0]]["pm25"], 30.0)
                self.assertEqual(audit, {
                    "status": "existing_run_official_files",
                    "source_files": [str(reviewed.resolve()), str(raw_file.resolve())],
                })
                self.assertTrue(raw_file.is_file())
                save_ledger.assert_not_called()
                self.assertEqual(ledger.read_bytes(), b"ledger contents")

    def test_offline_entry_loads_archive_without_platform_or_long_term_ledger_writes(self) -> None:
        with TemporaryDirectory() as folder:
            root = Path(folder).resolve()
            run_dir = root / "20260824_120000"
            raw = run_dir / "原始数据"
            raw.mkdir(parents=True)
            cutoff = self.raw_period[1]
            effective = raw / "本年城市日值有效值台账快照.json"
            effective.write_text(json.dumps(self._city_snapshot(True)), encoding="utf-8")
            station_snapshot = raw / f"四国控站官方日均台账快照_{self.week_start}_{cutoff}.json"
            station_snapshot.write_text(json.dumps({
                "data_type": "platform_official_station_pm25_daily_raw",
                "start_date": self.week_start.isoformat(),
                "end_date": cutoff.isoformat(),
                "records": {
                    station: {
                        (self.week_start + timedelta(days=i)).isoformat(): 20.0
                        for i in range(7)
                    }
                    for station in TARGET_STATIONS
                },
            }), encoding="utf-8")
            for _, filename in build_required_weekly_report_filenames(self.report_date):
                if "current_calendar_" not in filename:
                    (raw / filename).write_bytes(bytes.fromhex("D0CF11E0A1B11AE1") + b"0" * 1_100)

            city_ledger = root / "city.json"
            station_ledger = root / "station.json"
            city_ledger.write_bytes(b"original city ledger")
            station_ledger.write_bytes(b"original station ledger")
            before = {path: path.read_bytes() for path in (city_ledger, station_ledger)}
            noise_rows = complete_noise_rows(cutoff)
            boundary = (cutoff - timedelta(days=2)).isoformat()

            def read_noise_segment(path, source):
                return [
                    row for row in noise_rows
                    if (row["时间"] <= boundary) == ("_审核_" in path.name)
                ]

            with ExitStack() as stack:
                for name in (
                    "download_city_daily_data", "download_text_report", "run_noise_download",
                    "acquire_official_report", "import_excel_manual_overrides",
                    "save_city_daily_ledger", "save_station_daily_ledger",
                ):
                    stack.enter_context(patch.object(
                        weekly_charts, name, side_effect=AssertionError(f"离线不能调用 {name}"),
                    ))
                stack.enter_context(patch.object(weekly_charts, "CITY_DAILY_LEDGER_PATH", city_ledger))
                stack.enter_context(patch.object(weekly_charts, "STATION_DAILY_LEDGER_PATH", station_ledger))
                stack.enter_context(patch.object(weekly_charts, "parse_city_daily", return_value={
                    "景德镇市": {date(2025, 8, 1): {"pm25": 13.0, "o3": 65.0}},
                }))
                stack.enter_context(patch.object(weekly_charts, "parse_county_comparison", return_value=[]))
                parse_noise = stack.enter_context(patch.object(
                    weekly_charts, "parse_noise_query_rows", side_effect=read_noise_segment,
                ))
                generate = stack.enter_context(patch.object(weekly_charts, "generate_weekly_outputs"))
                stack.enter_context(patch.object(weekly_charts, "open_output_directory"))
                # 同目录还有官方表时，检查和离线生成都优先选有效的四站快照。
                station_status = next(
                    item for item in check_weekly_materials(self.report_date, run_dir)
                    if item[0].startswith("四国控站")
                )
                self.assertEqual(station_status[1:], (True, station_snapshot))
                parse_noise.reset_mock()
                result = weekly_main([
                    "--report-date", self.report_date.isoformat(),
                    "--existing-run-dir", str(raw), "--quiet",
                ])
                self.assertEqual(result, 0)
                payload_path = run_dir / "每周图表数据台账.json"
                generate.assert_called_once_with(run_dir, payload_path)
                payload = json.loads(payload_path.read_text(encoding="utf-8"))
                self.assertEqual(payload["city_days"][0]["target"], 99.0)
                self.assertEqual(min(payload["calendar"]["current_pm25"]), "2026-07-27")
                self.assertEqual(max(payload["calendar"]["current_pm25"]), "2026-08-23")
                self.assertEqual(payload["calendar"]["current_o3"], {})
                self.assertEqual(payload["city_daily_local_reuse"]["effective_snapshot_file"], str(effective))
                self.assertEqual(payload["station_daily_local_reuse"]["snapshot_file"], str(station_snapshot))
                self.assertEqual(payload["noise_source_archive"], str(raw))
                prior_file = next(raw.glob("city_daily_weekly_prior_full_month_reviewed_*.xls"))
                county_file = next(raw.glob("区县累计同比_原始_*.xls"))
                self.assertEqual(payload["prior_city_month_cache"], {
                    "status": "existing_run_official_file",
                    "source_file": str(prior_file),
                })
                self.assertEqual(payload["county_official_cache"], {
                    "status": "existing_run_official_file",
                    "source_file": str(county_file),
                })
                self.assertEqual(payload["county_source"], str(county_file))
                self.assertEqual(parse_noise.call_count, 2)
                self.assertEqual(
                    {call.args[1] for call in parse_noise.call_args_list},
                    {"本年审核（截止日前两日以前）", "本年原始（截止日最近两日）"},
                )

                # 原始段文件头仍有效，但丢失整段数据，应报告这份文件且不出图。
                parse_noise.side_effect = lambda path, label: (
                    [] if "_原始_" in path.name else read_noise_segment(path, label)
                )
                self.assertEqual(weekly_main([
                    "--report-date", self.report_date.isoformat(),
                    "--existing-run-dir", str(raw), "--quiet",
                ]), 3)
                failure = (run_dir / "生成失败.txt").read_text(encoding="utf-8")
                self.assertIn(next(raw.glob("噪声日均值_原始_*.xlsx")).name, failure)
                generate.assert_called_once()
            self.assertEqual({path: path.read_bytes() for path in before}, before)

    def test_weekly_noise_reports_rejected_segment_even_with_valid_file_header(self) -> None:
        cutoff = date(2028, 1, 2)
        with TemporaryDirectory() as folder:
            run_dir = Path(folder) / "run"
            raw = run_dir / "原始数据"
            raw.mkdir(parents=True)
            expected = "噪声日均值_原始_本年末两日_2028-01-01至2028-01-02.xlsx"
            planned = [
                filename for _, filename in build_required_weekly_report_filenames(date(2028, 1, 3))
                if filename.startswith("噪声")
            ]
            self.assertEqual(planned, [expected])
            (raw / expected).write_bytes(bytes.fromhex("D0CF11E0A1B11AE1") + b"0" * 1_100)
            with patch.object(weekly_charts, "parse_noise_query_rows", return_value=[]) as read:
                rows, missing = weekly_charts._reuse_weekly_noise(cutoff, run_dir)
                read.assert_called_once_with(raw / expected, "本年原始（截止日最近两日）")
                self.assertEqual(rows, [])
                self.assertEqual(missing, [expected])

    def test_parse_noise_query_rows_normalizes_trailing_space_for_rates(self) -> None:
        cutoff = date(2026, 1, 1)
        wb = Workbook()
        ws = wb.active
        ws.append(["城市", "区县", "唯一编码", "站点", "时间", "站点类型", "Ln(dB)"])
        for index, site in enumerate(JDZ_NOISE_SITES, start=1):
            ws.append(["景德镇市", "市辖区", f"ID{index}", f"{site} ", "2026-01-01", 4, 56])
        with TemporaryDirectory() as folder:
            path = Path(folder) / "noise.xlsx"
            wb.save(path)
            rows = parse_noise_query_rows(path, "raw")
        self.assertEqual(len(rows), len(JDZ_NOISE_SITES))
        self.assertTrue(all(row["站点"] in JDZ_NOISE_SITES for row in rows))
        rates, _ = calculate_noise_rates(rows, cutoff=cutoff)
        self.assertAlmostEqual(rates["高新区"], 0.0)

    def test_station_ledger_keeps_other_dates_committed_during_download(self) -> None:
        with TemporaryDirectory() as folder:
            root = Path(folder)
            ledger = root / "stations.json"
            first_day = date(2026, 1, 1)
            second_day = date(2026, 1, 2)

            def validate(path, *, start_date, end_date):
                return {station: {start_date: 20.0} for station in TARGET_STATIONS}

            def download_after_other_run(start, end, destination):
                # 本轮等待下载时，另一轮先完成另一日期的登记。
                prepare_station_daily_from_ledger(
                    ledger_path=ledger, raw_dir=root, start_date=second_day, end_date=second_day,
                    downloader=lambda start, end, path: path,
                )
                return destination

            with patch.object(weekly_charts, "validate_station_daily_range", side_effect=validate):
                prepare_station_daily_from_ledger(
                    ledger_path=ledger, raw_dir=root, start_date=first_day, end_date=first_day,
                    downloader=download_after_other_run,
                )
            records = json.loads(ledger.read_text(encoding="utf-8"))["records"]
            for station in TARGET_STATIONS:
                self.assertEqual(set(records[station]), {first_day.isoformat(), second_day.isoformat()})

    def test_prepare_station_daily_only_fills_missing_days_without_overwriting_existing(
        self,
    ) -> None:
        with TemporaryDirectory() as folder:
            root = Path(folder)
            ledger_path = root / "station_ledger.json"
            raw_dir = root / "raw"
            raw_dir.mkdir()
            hist_dir = root / "history" / "2026-01-03" / "原始数据"
            hist_dir.mkdir(parents=True)
            archive_file = hist_dir / "四国控站日均原始_2026-01-01_2026-01-03.xls"
            archive_file.write_bytes(b"stub")

            existing_ledger = {
                "version": 1,
                "records": {
                    station: {
                        "2026-01-01": {"station": station, "pm25_raw": 32.0}
                    }
                    for station in TARGET_STATIONS
                },
                "change_history": [],
            }
            blank_station = TARGET_STATIONS[0]
            existing_ledger["records"][blank_station]["2026-01-01"]["pm25_raw"] = None
            ledger_path.write_text(
                json.dumps(existing_ledger, ensure_ascii=False), encoding="utf-8"
            )

            fake_parsed = {
                station: {
                    date(2026, 1, 1): 17.0,
                    date(2026, 1, 2): 18.0,
                    date(2026, 1, 3): 19.0,
                }
                for station in TARGET_STATIONS
            }
            with patch.object(
                weekly_charts, "validate_station_daily_range", return_value=fake_parsed
            ):
                records, audit = prepare_station_daily_from_ledger(
                    ledger_path=ledger_path,
                    raw_dir=raw_dir,
                    start_date=date(2026, 1, 1),
                    end_date=date(2026, 1, 2),
                    downloader=lambda *_args: self.fail("历史材料已经补齐，不应下载"),
                    historical_roots=[root / "history"],
                )
            for station in TARGET_STATIONS:
                self.assertEqual(
                    records[station][date(2026, 1, 1)], None if station == blank_station else 32.0
                )
                self.assertEqual(records[station][date(2026, 1, 2)], 18.0)
            stored = json.loads(ledger_path.read_text(encoding="utf-8"))
            self.assertEqual(stored["records"][blank_station]["2026-01-03"]["pm25_raw"], 19.0)
            self.assertEqual(stored["change_history"], [])
            self.assertEqual(audit["historical_imports"], [str(archive_file.resolve())])
            with patch.object(Path, "glob", side_effect=AssertionError("台账已齐，不应扫描归档")):
                repeated, audit = prepare_station_daily_from_ledger(
                    ledger_path=ledger_path,
                    raw_dir=raw_dir,
                    start_date=date(2026, 1, 1),
                    end_date=date(2026, 1, 2),
                    downloader=lambda *_args: self.fail("台账齐全，不应下载"),
                    historical_roots=[root / "history"],
                )
            self.assertEqual(repeated, records)
            self.assertEqual(audit["historical_imports"], [])

    def test_prepare_city_daily_does_not_save_ledger_when_station_lists_conflict(
        self,
    ) -> None:
        with TemporaryDirectory() as folder:
            root = Path(folder)
            ledger_path = root / "city_ledger.json"
            raw_dir = root / "raw"
            raw_dir.mkdir()
            initial_ledger = {"version": 1, "records": {}, "monthly_review_records": {}}
            save_ledger(ledger_path, initial_ledger)
            before_bytes = ledger_path.read_bytes()

            file_a = raw_dir / "a.xls"
            file_b = raw_dir / "b.xls"
            file_a.write_bytes(b"a")
            file_b.write_bytes(b"b")
            calls = {"n": 0}

            def fake_downloader(source_kind, start_date, end_date):
                calls["n"] += 1
                if calls["n"] == 1:
                    return file_a, [{"name": "站A"}]
                return file_b, [{"name": "站B"}]

            def fake_parse(paths):
                return {
                    city: {date(2026, 1, 1): {"pm25": 20.0, "o3": 80.0, "aqi": 40.0}}
                    for city in CITY_ORDER
                }

            with (
                patch.object(weekly_charts, "parse_city_daily", side_effect=fake_parse),
                patch.object(weekly_charts, "validate_city_daily_range"),
                patch.object(
                    weekly_charts, "merge_city_daily_source", wraps=weekly_charts.merge_city_daily_source
                ) as merge,
                patch.object(
                    weekly_charts,
                    "missing_city_daily_dates",
                    side_effect=[[date(2026, 1, 1)], [date(2026, 1, 2)]],
                ),
            ):
                with self.assertRaisesRegex(WeeklyChartError, "国控站清单不一致"):
                    prepare_city_daily_from_ledger(
                        ledger_path=ledger_path,
                        raw_dir=raw_dir,
                        reviewed_period=(date(2026, 1, 1), date(2026, 1, 1)),
                        raw_period=(date(2026, 1, 2), date(2026, 1, 2)),
                        downloader=fake_downloader,
                    )
            merge.assert_not_called()
            self.assertEqual(ledger_path.read_bytes(), before_bytes)

    def test_prepare_city_daily_saves_once_after_matching_download_segments(self) -> None:
        reviewed_day = date(2026, 1, 1)
        raw_day = date(2026, 1, 2)
        with TemporaryDirectory() as folder:
            root = Path(folder)
            ledger = root / "city.json"
            stations = [{"code": "001", "name": "站A"}]
            reviewed_file = root / "reviewed.xls"
            raw_file = root / "raw.xls"

            def read_report(paths):
                day = reviewed_day if paths[0] == reviewed_file else raw_day
                return {city: {day: {"pm25": 20.0, "o3": 80.0, "aqi": 40.0}} for city in CITY_ORDER}

            with (
                patch.object(weekly_charts, "parse_city_daily", side_effect=read_report),
                patch.object(
                    weekly_charts, "save_city_daily_ledger", wraps=weekly_charts.save_city_daily_ledger
                ) as save,
            ):
                daily, matched, audit = prepare_city_daily_from_ledger(
                    ledger_path=ledger,
                    raw_dir=root,
                    reviewed_period=(reviewed_day, reviewed_day),
                    raw_period=(raw_day, raw_day),
                    downloader=lambda kind, *_: (
                        reviewed_file if kind == "reviewed" else raw_file, list(stations)
                    ),
                )
                save.assert_called_once()
            self.assertEqual(matched, stations)
            self.assertEqual(list(daily["景德镇市"]), [reviewed_day, raw_day])
            self.assertEqual(audit["downloaded_files"], [
                str(reviewed_file.resolve()), str(raw_file.resolve()),
            ])
            self.assertTrue(ledger.is_file())


if __name__ == "__main__":
    unittest.main()
