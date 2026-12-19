from __future__ import annotations

import unittest
import io
import json
import shutil
from contextlib import ExitStack, redirect_stdout
from types import SimpleNamespace
from datetime import date, timedelta
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest.mock import patch

from openpyxl import Workbook, load_workbook
from jingdezhen_air.storage.official_cache import acquire_official_report, report_request_key

import jingdezhen_air.workflows.launcher as briefing_launcher
import jingdezhen_air.workflows.weekly_charts as weekly_charts
from jingdezhen_air.storage.city_daily import load_ledger, merge_city_daily_source, save_ledger
from jingdezhen_air.workflows.daily_charts import TARGET_STATIONS
from jingdezhen_air.workflows.weekly_charts import (
    AIR_TEMPLATE,
    CITY_ORDER,
    JDZ_NOISE_SITES,
    MASTER_TEMPLATE,
    WeeklyChartError,
    WeeklyMaterials,
    _assemble_weekly_payload,
    _find_or_reuse_same_day_file,
    apply_weekly_city_effective_values,
    build_station_week_payload,
    extract_calendar_pollutant_values,
    calculate_noise_rates,
    build_county_comparison_cache_query,
    prepare_weekly_materials,
    load_weekly_materials,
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


# 构造日期与站点完整的噪声记录。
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
    # 验证已有运行目录无需联网即可读取快照。
    def test_existing_run_dir_reads_stage4_snapshots_without_network(self) -> None:
        project = Path(__file__).resolve().parents[1]
        baseline_run = (
            project / "每周图表归档" / "2026-08-24" / "20260824_080039"
        )
        baseline_materials = load_weekly_materials(date(2026, 8, 24), baseline_run)
        baseline = _assemble_weekly_payload(
            dates=baseline_materials.dates_data,
            city=baseline_materials.city_daily_data,
            prior_month=baseline_materials.prior_month_data,
            stations=baseline_materials.station_daily_data,
            county=baseline_materials.county_data,
            noise=baseline_materials.noise_data,
        )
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
            # 拦截离线读取期间不应出现的站点下载。
            def station_downloader(start: date, end: date, destination: Path):
                shutil.copy2(station_official, destination)
                return weekly_charts._StationDownloadResult(
                    file_path=destination, station_daily_data=weekly_charts.parse_station_daily(destination))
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
                patch("jingdezhen_air.workflows.weekly_charts.sync_playwright", side_effect=AssertionError("network")),
                patch("jingdezhen_air.workflows.weekly_charts.download_city_daily_data", side_effect=AssertionError("download")),
                patch("jingdezhen_air.workflows.weekly_charts.download_text_report", side_effect=AssertionError("download")),
                patch("jingdezhen_air.workflows.weekly_charts.run_noise_download", side_effect=AssertionError("download")),
                patch("jingdezhen_air.portal.access_lock.platform_access", side_effect=AssertionError("platform lock")),
            ):
                rebuilt_materials = load_weekly_materials(date(2026, 8, 24), run)
                rebuilt = _assemble_weekly_payload(
                    dates=rebuilt_materials.dates_data,
                    city=rebuilt_materials.city_daily_data,
                    prior_month=rebuilt_materials.prior_month_data,
                    stations=rebuilt_materials.station_daily_data,
                    county=rebuilt_materials.county_data,
                    noise=rebuilt_materials.noise_data,
                )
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

    # 验证区县累计表按精确条件缓存。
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

            # 模拟区县下载并记录调用。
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
            source = (project / "jingdezhen_air" / "workflows" / "weekly_charts.py").read_text(encoding="utf-8")
            self.assertNotIn("from jingdezhen_air.storage.county_daily", source)
            self.assertIn("区县浓度及同比变化情况表", source)

    # 验证上年完整月份按请求复用官方表。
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

            # 检查候选城市表是否覆盖整月。
            def validator(path: Path) -> bool:
                validate_city_daily_range(
                    parse_city_daily([path]),
                    start_date=date(2025, 8, 1),
                    end_date=date(2025, 8, 31),
                )
                return True

            # 模拟上年报表下载入口。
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

    # 验证城市来源台账与真实周一致且只补缺日。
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

            # 按请求日期提供测试城市表。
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

    # 验证城市有效值同时进入日历、日排名和周均。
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
            audit = apply_weekly_city_effective_values(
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
            self.assertEqual(selected, root / "本年城市日值有效值台账快照.json")
            self.assertTrue(effective)
            self.assertEqual(rebuilt, daily)

    # 验证四站日值复用整周记录且只补缺日。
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

            # 按缺段请求提供四站材料。
            def downloader(start: date, end: date, destination: Path):
                calls.append((start, end))
                shutil.copy2(official, destination)
                return weekly_charts._StationDownloadResult(
                    file_path=destination, station_daily_data=weekly_charts.parse_station_daily(destination))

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

    # 验证下载前优先导入已有官方归档。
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

    # 验证本地优先结果符合实周，再次执行不下载空气材料。
    def test_stage4_normal_local_first_matches_real_week_and_repeat_avoids_air_downloads(self) -> None:
        project = Path(__file__).resolve().parents[1]
        baseline_run = (
            project / "每周图表归档" / "2026-08-24" / "20260824_080039"
        )
        baseline_materials = load_weekly_materials(date(2026, 8, 24), baseline_run)
        baseline = _assemble_weekly_payload(
            dates=baseline_materials.dates_data,
            city=baseline_materials.city_daily_data,
            prior_month=baseline_materials.prior_month_data,
            stations=baseline_materials.station_daily_data,
            county=baseline_materials.county_data,
            noise=baseline_materials.noise_data,
        )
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

            # 为周图流程提供隔离噪声资料。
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
                first_materials = prepare_weekly_materials(
                    date(2026, 8, 24), root / "runs" / "run1", Path("unused"), False
                )
                second_materials = prepare_weekly_materials(
                    date(2026, 8, 24), root / "runs" / "run2", Path("unused"), False
                )
            first = _assemble_weekly_payload(
                dates=first_materials.dates_data,
                city=first_materials.city_daily_data,
                prior_month=first_materials.prior_month_data,
                stations=first_materials.station_daily_data,
                county=first_materials.county_data,
                noise=first_materials.noise_data,
            )
            second = _assemble_weekly_payload(
                dates=second_materials.dates_data,
                city=second_materials.city_daily_data,
                prior_month=second_materials.prior_month_data,
                stations=second_materials.station_daily_data,
                county=second_materials.county_data,
                noise=second_materials.noise_data,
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

    # 验证跨周只请求新增城市和站点日期。
    def test_stage4_next_week_only_requests_new_city_and_station_dates(self) -> None:
        with TemporaryDirectory() as temporary:
            root = Path(temporary)
            city_ledger = root / "city.json"
            ledger = load_ledger(city_ledger)
            reviewed_days = [date(2026, 7, 27) + timedelta(days=index) for index in range(5)]
            raw_days = [date(2026, 8, 1) + timedelta(days=index) for index in range(29)]

            # 按日期生成城市样本行。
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

            # 记录跨周的城市请求范围。
            def city_downloader(kind: str, start: date, end: date):
                city_calls.append((kind, start, end))
                destination = root / f"city-{kind}-{start}-{end}.xls"
                shutil.copy2(seed_file, destination)
                return destination, []

            new_city_day = city_rows([date(2026, 8, 30)])
            (root / "city-run").mkdir()
            with patch("jingdezhen_air.workflows.weekly_charts.parse_city_daily", return_value=new_city_day):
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

            # 记录跨周的站点请求范围。
            def station_downloader(start: date, end: date, destination: Path):
                station_calls.append((start, end))
                shutil.copy2(seed_file, destination)
                return weekly_charts._StationDownloadResult(
                    file_path=destination, station_daily_data=weekly_charts.parse_station_daily(destination))

            first_station_rows = {
                station: {
                    date(2026, 8, 24) + timedelta(days=index): 10.0
                    for index in range(6)
                }
                for station in TARGET_STATIONS
            }
            with patch("jingdezhen_air.workflows.weekly_charts.parse_station_daily", return_value=first_station_rows):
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
            with patch("jingdezhen_air.workflows.weekly_charts.parse_station_daily", return_value=final_station_rows):
                prepare_station_daily_from_ledger(
                    ledger_path=station_ledger,
                    raw_dir=station_raw,
                    start_date=date(2026, 8, 24),
                    end_date=date(2026, 8, 30),
                    downloader=station_downloader,
                )
            self.assertEqual(station_calls, [(date(2026, 8, 30), date(2026, 8, 30))])

    # 验证周图站日来源独立于小时台账。
    def test_weekly_station_daily_source_never_uses_hourly_ledger(self) -> None:
        source = (
            Path(__file__).resolve().parents[1]
            / "jingdezhen_air"
            / "workflows"
            / "weekly_charts.py"
        ).read_text(
            encoding="utf-8"
        )
        self.assertNotIn("from jingdezhen_air.storage.station_hourly", source)
        self.assertIn("materialize_station_daily", source)

    # 验证周图使用统一正式空气模板。
    def test_weekly_air_charts_use_the_unified_formal_air_template(self) -> None:
        self.assertEqual(AIR_TEMPLATE.name, "空气质量模板-hbk.xlsx")

    # 验证日历模板涵盖八月至十二月。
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

    # 验证臭氧摘要使用包含端点的第九十百分位。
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

    # 验证日历隐藏上月并支持单行布局。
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

    # 验证日历标题沿用模板排版。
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

    # 验证原生周图按模板对象尺寸导出。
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
        entry = (
            Path(__file__).resolve().parents[1]
            / "jingdezhen_air"
            / "workflows"
            / "weekly_charts.py"
        ).read_text(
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

    # 验证区县标题只更新动态年份。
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

    # 验证比较图按模板条形顺序采用降序数据。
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

    # 验证颜色与模板城市一致。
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

    # 验证排名图保留关联数字格式。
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

    # 验证只报告缺失的区县材料。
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

            printed: list[str] = []
            with (
                patch(
                    "jingdezhen_air.workflows.weekly_charts.parse_city_daily",
                    return_value={"景德镇市": {date(2026, 8, 1): {"pm25": 1.0}}},
                ),
                patch("jingdezhen_air.workflows.weekly_charts.calculate_city_daily_ranks_and_weekly_means"),
                patch("jingdezhen_air.workflows.weekly_charts.validate_station_week_file"),
                patch("jingdezhen_air.workflows.weekly_charts.parse_county_comparison"),
                patch("jingdezhen_air.workflows.weekly_charts.noise_file_has_coverage", return_value=True),
                patch(
                    "jingdezhen_air.workflows.weekly_charts.progress",
                    side_effect=lambda message="", **kwargs: printed.append(message),
                ),
            ):
                statuses = check_weekly_materials(report_date, run_dir)
                complete = check_and_write_weekly_material_status(report_date, run_dir)

            self.assertFalse(complete)
            self.assertEqual(
                [label for label, valid, _ in statuses if not valid],
                ["区县累计同比"],
            )
            status_text = "\n".join(printed)
            self.assertIn("[×] 区县累计同比", status_text)
            self.assertIn("本次成功文件已保留，下次只补缺失项", status_text)
            self.assertFalse((run_dir / "每周七图数据准备情况.txt").exists())

    # 验证准备失败保留已下载文件且不出图。
    def test_prepare_failure_keeps_downloads_and_never_generates(self) -> None:
        report_date = date(2026, 8, 9)
        with TemporaryDirectory() as temporary:
            output_root = Path(temporary) / "archive"

            # 写完首份材料后故意抛错以检查失败路径。
            def fail_after_first_file(*args, **kwargs):
                run_dir = args[1]
                raw_dir = run_dir / "原始数据"
                raw_dir.mkdir(parents=True, exist_ok=True)
                saved = raw_dir / "already-downloaded.xls"
                saved.write_bytes(bytes.fromhex("D0CF11E0A1B11AE1") + b"0" * 1_100)
                raise WeeklyChartError("区县累计同比下载失败")

            with (
                patch(
                    "jingdezhen_air.workflows.weekly_charts.prepare_weekly_materials",
                    side_effect=fail_after_first_file,
                ),
                patch("jingdezhen_air.workflows.weekly_charts.generate_weekly_outputs") as generate,
                patch("jingdezhen_air.workflows.weekly_charts.open_output_directory") as opener,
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
            failure_text = (run_dir / "生成失败.txt").read_text(encoding="utf-8")
            self.assertIn("区县累计同比下载失败", failure_text)
            self.assertIn("本次成功文件已保留，下次只补缺失项。", failure_text)
            self.assertFalse((run_dir / "数据准备失败.txt").exists())
            self.assertFalse((run_dir / "数据准备完成.txt").exists())
            generate.assert_not_called()
            opener.assert_not_called()

    # 验证指定已有目录时明确离线生成。
    def test_existing_run_generation_is_explicitly_offline(self) -> None:
        report_date = date(2026, 8, 9)
        with TemporaryDirectory() as temporary:
            run_dir = Path(temporary) / "20260809_120000"
            (run_dir / "原始数据").mkdir(parents=True)
            dates_data = object()
            city_data = object()
            prior_data = object()
            station_data = object()
            county_data = object()
            noise_data = object()
            materials = WeeklyMaterials(
                dates_data=dates_data,
                city_daily_data=city_data,
                prior_month_data=prior_data,
                station_daily_data=station_data,
                county_data=county_data,
                noise_data=noise_data,
            )
            payload = {
                "week_start": "2026-07-27",
                "cutoff": "2026-08-02",
            }
            with (
                patch(
                    "jingdezhen_air.workflows.weekly_charts.load_weekly_materials",
                    return_value=materials,
                ) as prepare_local,
                patch("jingdezhen_air.workflows.weekly_charts.prepare_weekly_materials") as prepare_online,
                patch(
                    "jingdezhen_air.workflows.weekly_charts._assemble_weekly_payload",
                    return_value=payload,
                ) as assemble,
                patch("jingdezhen_air.workflows.weekly_charts.generate_weekly_outputs") as generate,
                patch("jingdezhen_air.workflows.weekly_charts.open_output_directory") as opener,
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
            assemble.assert_called_once_with(
                dates=dates_data,
                city=city_data,
                prior_month=prior_data,
                stations=station_data,
                county=county_data,
                noise=noise_data,
            )
            generate.assert_called_once_with(
                run_dir.resolve(), run_dir.resolve() / "每周图表数据台账.json"
            )
            opener.assert_called_once_with(run_dir.resolve())

    # 验证仅下载成功不打开目录。
    def test_weekly_download_only_success_does_not_open_directory(self) -> None:
        report_date = date(2026, 8, 9)
        with TemporaryDirectory() as temporary:
            with (
                patch("jingdezhen_air.workflows.weekly_charts.open_output_directory") as opener,
                patch("jingdezhen_air.workflows.weekly_charts.prepare_weekly_materials") as prepare_online,
                patch("jingdezhen_air.workflows.weekly_charts.load_weekly_materials") as prepare_local,
                patch("jingdezhen_air.workflows.weekly_charts.generate_weekly_outputs") as generate,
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
            self.assertFalse((run_dir / "每周图表数据台账.json").exists())
            self.assertFalse((run_dir / "下载与图表复核清单.txt").exists())
            self.assertTrue((run_dir / "数据准备完成.txt").is_file())
            self.assertFalse((run_dir / "仅下载完成.txt").exists())

        self.assertEqual(result, 0)
        prepare_online.assert_not_called()
        prepare_local.assert_not_called()
        generate.assert_not_called()
        opener.assert_not_called()

    # 验证在线取材先于出图或写完成标记。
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
                dates_data = object()
                city_data = object()
                prior_data = object()
                station_data = object()
                county_data = object()
                noise_data = object()
                materials = WeeklyMaterials(
                    dates_data=dates_data,
                    city_daily_data=city_data,
                    prior_month_data=prior_data,
                    station_daily_data=station_data,
                    county_data=county_data,
                    noise_data=noise_data,
                )
                with (
                    patch.object(weekly_charts, "prepare_weekly_materials", return_value=materials) as prepare,
                    patch.object(weekly_charts, "load_weekly_materials") as load,
                    patch.object(weekly_charts, "_assemble_weekly_payload", return_value={
                        "week_start": "2026-07-27", "cutoff": "2026-08-02",
                    }) as assemble,
                    patch.object(weekly_charts, "check_and_write_weekly_material_status", return_value=True) as check,
                    patch.object(weekly_charts, "generate_weekly_outputs") as generate,
                    patch.object(weekly_charts, "open_output_directory") as open_directory,
                ):
                    self.assertEqual(weekly_main(arguments), 0)
                run_dir = next((output_root / report_date.isoformat()).iterdir())
                prepare.assert_called_once_with(report_date, run_dir, state, True)
                load.assert_not_called()
                self.assertEqual((run_dir / "数据准备完成.txt").is_file(), download_only)
                self.assertFalse((run_dir / "仅下载完成.txt").exists())
                if download_only:
                    assemble.assert_not_called()
                    check.assert_called_once_with(report_date, run_dir)
                    generate.assert_not_called()
                    open_directory.assert_not_called()
                    self.assertFalse((run_dir / "每周图表数据台账.json").exists())
                    self.assertFalse((run_dir / "下载与图表复核清单.txt").exists())
                else:
                    assemble.assert_called_once_with(
                        dates=dates_data,
                        city=city_data,
                        prior_month=prior_data,
                        stations=station_data,
                        county=county_data,
                        noise=noise_data,
                    )
                    check.assert_not_called()
                    generate.assert_called_once_with(run_dir, run_dir / "每周图表数据台账.json")
                    open_directory.assert_called_once_with(run_dir)

    # 验证菜单先准备再离线出图。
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

            # 记录两次周图脚本调用及参数。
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

    # 验证菜单允许只保存材料。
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

            # 模拟准备成功，检查后续不再出图。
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

    # 验证月初日历仅需原始表。
    def test_calendar_month_start_uses_one_raw_file(self) -> None:
        filenames = [name for _, name in build_required_weekly_report_filenames(date(2026, 9, 7))]
        self.assertIn(
            "city_daily_weekly_current_calendar_raw_2026-08-31_2026-09-06.xls",
            filenames,
        )
        self.assertFalse(
            any("current_calendar_reviewed" in name for name in filenames)
        )

    # 验证审核切换后的日历按来源分段。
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

    # 验证跳过内容错误的较新缓存。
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

            # 仅接受符合外层预期内容的候选文件。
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

    # 验证日历数据允许包含上月末尾日期。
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

    # 验证单站缺测保留为空。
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

    # 验证同日全部站点缺失会中止。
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

    # 验证站点校验核对下载件内容。
    def test_station_file_validator_checks_downloaded_contents(self) -> None:
        week_start = date(2026, 7, 20)
        parsed = {
            station: {
                week_start + timedelta(days=index): float(index)
                for index in range(7)
            }
            for station in TARGET_STATIONS
        }
        with patch("jingdezhen_air.workflows.weekly_charts.parse_station_daily", return_value=parsed):
            self.assertTrue(validate_station_week_file(Path("station.xls"), week_start))

    # 验证读取真实 XLSX 并保留带标记夜间声级。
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

    # 验证缺少截止日时停止统计。
    def test_noise_rates_stop_when_cutoff_day_is_missing(self) -> None:
        cutoff = date(2026, 1, 3)
        rows = [row for row in complete_noise_rows(cutoff) if row["时间"] != "2026-01-03"]

        with self.assertRaisesRegex(WeeklyChartError, "2026-01-03"):
            calculate_noise_rates(rows, cutoff=cutoff)

    # 验证单站缺测从该站分母中剔除。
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

    # 验证同日缺两站时停止统计。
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

    # 验证达标率按模板自然日口径计算。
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

    # 构造指定类型的城市快照。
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

    # 在测试目录写入城市表材料。
    def _write_city_excel_materials(self, raw_dir: Path) -> list[Path]:
        paths = []
        for _, filename in build_required_weekly_report_filenames(self.report_date):
            if "current_calendar_" in filename:
                path = raw_dir / filename
                path.write_bytes(bytes.fromhex("D0CF11E0A1B11AE1") + b"0" * 1_100)
                paths.append(path)
        return paths

    # 提取清单中的城市材料状态。
    def _city_status(self, run_dir: Path) -> list[tuple[str, bool, Path]]:
        return [
            item for item in check_weekly_materials(self.report_date, run_dir)
            if item[0].startswith("城市日均")
        ]

    # 取固定报告期的四站本周必备 Excel 对照表项，供离线读取直接调用。
    def _station_file_spec(self):
        dates_data = weekly_charts._calculate_weekly_material_dates(self.report_date)
        return next(file_spec for file_spec in weekly_charts._build_required_file_list(dates_data)
                    if file_spec.material_type == "last_week_four_stations_daily")

    # 独立调用城市离线读取流程。
    def _read_offline_city(self, run_dir: Path):
        dates_data = weekly_charts._calculate_weekly_material_dates(self.report_date)
        required_file_by_material_type = {
            file_spec.material_type: file_spec
            for file_spec in weekly_charts._build_required_file_list(dates_data)
        }
        result = weekly_charts._load_current_city_daily(
            dates_data=dates_data,
            required_file_by_material_type=required_file_by_material_type,
            run_dir=run_dir,
        )
        return result.data, result.audit

    # 验证优先读取有效快照并保留值和来源。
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

    # 验证坏城市快照同时阻断检查和离线 Excel 回退。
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
                        load_weekly_materials(self.report_date, run_dir)
                    self.assertIn(broken.name, str(raised.exception))
                    parse_excel.assert_not_called()

    # 验证拒绝越界日期和异常城市值。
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
                    load_weekly_materials(self.report_date, run)

    # 验证四站快照损坏与不存在时采用不同回退规则。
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

            # 查询当前测试目录中四站的材料状态。
            def station_status():
                return next(item for item in check_weekly_materials(self.report_date, run)
                            if item[0].startswith("四国控站"))

            # 在同一目录试读四站数据以对照检查结果。
            def load_stations():
                return weekly_charts._load_weekly_station_daily(
                    station_file_spec=self._station_file_spec(), run_dir=run)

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

    # 验证拒绝非有限和布尔站点观测。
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
                                station_file_spec=self._station_file_spec(), run_dir=run)
                parse.assert_not_called()

    # 验证两份快照都不存在时按同日策略使用 Excel。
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

            # 替换读表入口并提供当前候选对应的矩阵。
            def read_matrix(path):
                return reviewed_matrix if path.name == reviewed.name else raw_matrix

            with (
                patch("jingdezhen_air.workflows.daily_charts.read_xls_matrix", side_effect=read_matrix),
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

    # 验证离线入口不联网也不写长期台账。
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

            # 按当前查询段提供测试噪声记录。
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

    # 验证即使表头有效也拒绝内容异常的噪声分段。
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

    # 验证达标率计算使用去除尾部空格的字段。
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

    # 验证站点下载期间其他任务提交的日期不会丢失。
    def test_station_ledger_keeps_other_dates_committed_during_download(self) -> None:
        with TemporaryDirectory() as folder:
            root = Path(folder)
            ledger = root / "stations.json"
            first_day = date(2026, 1, 1)
            second_day = date(2026, 1, 2)

            # 模拟另一任务先更新台账再返回本次下载件。
            def download_after_other_run(start, end, destination):
                # 本轮等待下载时，另一轮先完成另一日期的登记。
                prepare_station_daily_from_ledger(
                    ledger_path=ledger, raw_dir=root, start_date=second_day, end_date=second_day,
                    downloader=lambda start, end, path: weekly_charts._StationDownloadResult(
                        file_path=path,
                        station_daily_data={station: {second_day: 20.0} for station in TARGET_STATIONS}))
                return weekly_charts._StationDownloadResult(
                    file_path=destination,
                    station_daily_data={station: {first_day: 20.0} for station in TARGET_STATIONS})

            prepare_station_daily_from_ledger(
                ledger_path=ledger, raw_dir=root, start_date=first_day, end_date=first_day,
                downloader=download_after_other_run)
            records = json.loads(ledger.read_text(encoding="utf-8"))["records"]
            for station in TARGET_STATIONS:
                self.assertEqual(set(records[station]), {first_day.isoformat(), second_day.isoformat()})

    # 验证历史补缺不覆盖已有站日记录。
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

    # 验证城市下载段的站点名单冲突时不保存。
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

            # 向不同下载段返回冲突站点名单。
            def fake_downloader(source_kind, start_date, end_date):
                calls["n"] += 1
                if calls["n"] == 1:
                    return file_a, [{"name": "站A"}]
                return file_b, [{"name": "站B"}]

            # 为冲突场景返回各段城市记录。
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

    # 验证各段名单一致后只保存一次城市台账。
    def test_prepare_city_daily_saves_once_after_matching_download_segments(self) -> None:
        reviewed_day = date(2026, 1, 1)
        raw_day = date(2026, 1, 2)
        with TemporaryDirectory() as folder:
            root = Path(folder)
            ledger = root / "city.json"
            stations = [{"code": "001", "name": "站A"}]
            reviewed_file = root / "reviewed.xls"
            raw_file = root / "raw.xls"

            # 按当前测试报表提供对应日期的城市样本。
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


class R01EntryTests(unittest.TestCase):
    report_date = date(2026, 8, 24)

    # 定位 R00 实验室中保留的固定周样本。
    def _sample_run_dir(self) -> Path:
        return (
            Path(__file__).resolve().parents[1]
            / "每周图表归档"
            / "2026-08-24"
            / "20260824_080039"
        )

    # 从固定周样本取得一份真实材料，不含伪造统计结果。
    def _frozen_materials(self) -> WeeklyMaterials:
        return load_weekly_materials(self.report_date, self._sample_run_dir())

    # 为只检查入口交接的用例提供六个可识别字段。
    def _identified_materials(self) -> tuple[WeeklyMaterials, tuple[object, ...]]:
        values = tuple(object() for _ in range(6))
        return WeeklyMaterials(*values), values

    # 验证正式仅下载只取材、检查材料并写唯一完成标记，不组装统计也不写台账与清单。
    def test_formal_download_only_order_and_markers(self) -> None:
        materials = self._frozen_materials()
        observed: dict[str, object] = {}
        original_check = weekly_charts.check_and_write_weekly_material_status

        # 包装原检查，记录检查时各产物的存在状态。
        def check_spy(report_date: date, run_dir: Path) -> bool:
            observed["payload"] = (run_dir / "每周图表数据台账.json").is_file()
            observed["checklist"] = (run_dir / "下载与图表复核清单.txt").is_file()
            observed["markers_before"] = (
                (run_dir / "数据准备完成.txt").is_file(),
                (run_dir / "仅下载完成.txt").is_file(),
            )
            result = original_check(report_date, run_dir)
            observed["success_marker_after_check"] = (
                run_dir / "数据准备完成.txt"
            ).is_file()
            return result

        with TemporaryDirectory() as folder:
            root = Path(folder)
            output_root = root / "archive"

            # 把固定周原始材料复制进本次新目录，再交回真实材料对象。
            def prepare_materials(
                report_date: date, run_dir: Path, state: Path, show_browser: bool
            ) -> WeeklyMaterials:
                shutil.copytree(
                    self._sample_run_dir() / "原始数据",
                    run_dir / "原始数据",
                    dirs_exist_ok=True,
                )
                return materials

            with (
                patch.object(weekly_charts, "AIR_TEMPLATE", root / "missing-template.xlsx"),
                patch.object(
                    weekly_charts,
                    "prepare_weekly_materials",
                    side_effect=prepare_materials,
                ) as prepare,
                patch.object(weekly_charts, "load_weekly_materials") as load,
                patch.object(
                    weekly_charts,
                    "check_and_write_weekly_material_status",
                    side_effect=check_spy,
                ) as check,
                patch.object(weekly_charts, "generate_weekly_outputs") as generate,
                patch.object(weekly_charts, "open_output_directory") as opener,
            ):
                result = weekly_main(
                    [
                        "--report-date",
                        self.report_date.isoformat(),
                        "--output-root",
                        str(output_root),
                        "--download-only",
                        "--quiet",
                    ]
                )

            run_dir = next((output_root / self.report_date.isoformat()).iterdir())
            self.assertEqual(result, 0)
            prepare.assert_called_once()
            self.assertEqual(prepare.call_args.args[0], self.report_date)
            self.assertEqual(prepare.call_args.args[1], run_dir)
            self.assertIs(prepare.call_args.args[3], False)
            load.assert_not_called()
            check.assert_called_once()
            generate.assert_not_called()
            opener.assert_not_called()
            self.assertFalse(observed["payload"])
            self.assertFalse(observed["checklist"])
            self.assertEqual(observed["markers_before"], (False, False))
            self.assertFalse(observed["success_marker_after_check"])
            self.assertFalse((run_dir / "每周图表数据台账.json").exists())
            self.assertFalse((run_dir / "下载与图表复核清单.txt").exists())
            self.assertTrue((run_dir / "数据准备完成.txt").is_file())
            self.assertFalse((run_dir / "仅下载完成.txt").exists())
            self.assertFalse((run_dir / "数据准备失败.txt").exists())
            self.assertFalse((run_dir / "生成失败.txt").exists())

    # 验证在线直出只取材并真实组装一次，不调用检查或离线读取。
    def test_online_direct_prepares_and_assembles_once(self) -> None:
        materials = self._frozen_materials()
        with TemporaryDirectory() as folder:
            output_root = Path(folder) / "archive"
            with (
                patch.object(
                    weekly_charts,
                    "prepare_weekly_materials",
                    return_value=materials,
                ) as prepare,
                patch.object(weekly_charts, "load_weekly_materials") as load,
                patch.object(
                    weekly_charts,
                    "_assemble_weekly_payload",
                    wraps=weekly_charts._assemble_weekly_payload,
                ) as assemble,
                patch.object(
                    weekly_charts, "check_and_write_weekly_material_status"
                ) as check,
                patch.object(weekly_charts, "generate_weekly_outputs") as generate,
                patch.object(weekly_charts, "open_output_directory") as opener,
            ):
                result = weekly_main(
                    [
                        "--report-date",
                        self.report_date.isoformat(),
                        "--output-root",
                        str(output_root),
                        "--quiet",
                    ]
                )

            self.assertEqual(result, 0)
            prepare.assert_called_once()
            load.assert_not_called()
            check.assert_not_called()
            assemble.assert_called_once_with(
                dates=materials.dates_data,
                city=materials.city_daily_data,
                prior_month=materials.prior_month_data,
                stations=materials.station_daily_data,
                county=materials.county_data,
                noise=materials.noise_data,
            )
            generate.assert_called_once()
            run_dir = generate.call_args.args[0]
            payload_path = generate.call_args.args[1]
            self.assertEqual(payload_path, run_dir / "每周图表数据台账.json")
            self.assertTrue(payload_path.is_file())
            opener.assert_called_once_with(run_dir)

    # 验证独立离线入口同时接受归档目录与原始数据子目录。
    def test_offline_accepts_archive_and_raw_subdirectory(self) -> None:
        for select_raw in (False, True):
            with self.subTest(select_raw=select_raw), TemporaryDirectory() as folder:
                root = Path(folder)
                archive = root / "archive"
                raw = archive / "原始数据"
                shutil.copytree(self._sample_run_dir() / "原始数据", raw)
                selected = raw if select_raw else archive
                with (
                    patch.object(weekly_charts, "prepare_weekly_materials") as prepare,
                    patch.object(
                        weekly_charts,
                        "load_weekly_materials",
                        wraps=weekly_charts.load_weekly_materials,
                    ) as load,
                    patch.object(weekly_charts, "generate_weekly_outputs") as generate,
                    patch.object(weekly_charts, "open_output_directory") as opener,
                ):
                    result = weekly_main(
                        [
                            "--report-date",
                            self.report_date.isoformat(),
                            "--existing-run-dir",
                            str(selected),
                            "--quiet",
                        ]
                    )

                self.assertEqual(result, 0)
                prepare.assert_not_called()
                load.assert_called_once_with(self.report_date, archive.resolve())
                generate.assert_called_once()
                opener.assert_called_once_with(archive.resolve())
                self.assertTrue((archive / "每周图表数据台账.json").is_file())

    # 验证第二进程重新加载时会拒绝准备后损坏的城市快照。
    def test_offline_second_phase_rejects_snapshot_corrupted_after_preparation(self) -> None:
        with TemporaryDirectory() as folder:
            archive = Path(folder) / "archive"
            raw = archive / "原始数据"
            shutil.copytree(self._sample_run_dir() / "原始数据", raw)
            (raw / "本年城市日值有效值台账快照.json").write_text(
                "{", encoding="utf-8"
            )
            with (
                patch.object(weekly_charts, "generate_weekly_outputs") as generate,
                patch.object(weekly_charts, "open_output_directory") as opener,
            ):
                result = weekly_main(
                    [
                        "--report-date",
                        self.report_date.isoformat(),
                        "--existing-run-dir",
                        str(archive),
                        "--quiet",
                    ]
                )
            self.assertEqual(result, 3)
            failure = (archive / "生成失败.txt").read_text(encoding="utf-8")
            self.assertIn("本年城市日值有效值台账快照.json", failure)
            generate.assert_not_called()
            opener.assert_not_called()

    # 验证启动器先下载后选仅保存时不再启动第二进程。
    def test_launcher_save_only_stops_after_download_phase(self) -> None:
        report_date = date.today()
        with TemporaryDirectory() as folder:
            project = Path(folder)
            run_dir = (
                project
                / "每周图表归档"
                / report_date.isoformat()
                / "20260824_080039"
            )
            calls: list[tuple[str, ...]] = []

            # 模拟第一阶段子进程写出完成标记。
            def fake_run_python(*arguments: str, **kwargs: object) -> int:
                calls.append(arguments)
                (run_dir / "原始数据").mkdir(parents=True)
                (run_dir / "数据准备完成.txt").write_text("完成\n", encoding="utf-8")
                return 0

            with (
                patch.object(briefing_launcher, "PROJECT", project),
                patch.object(briefing_launcher, "run_python", side_effect=fake_run_python),
                patch.object(briefing_launcher, "pause"),
                patch("builtins.input", return_value="2"),
            ):
                result = briefing_launcher.prepare_weekly_data_and_offer_generation()
            self.assertEqual(result, 0)
            self.assertEqual(len(calls), 1)
            self.assertIn("--download-only", calls[0])
            self.assertNotIn("--existing-run-dir", calls[0])

    # 验证全套入口通过新增目录和完成标记决定是否启动离线阶段。
    def test_suite_weekly_entry_checks_new_directory_and_marker(self) -> None:
        for has_marker in (True, False):
            with self.subTest(has_marker=has_marker), TemporaryDirectory() as folder:
                weekly_root = Path(folder) / "每周图表归档"
                calls: list[tuple[str, ...]] = []

                # 模拟周图子进程；只有带标记时才允许进入第二阶段。
                def fake_run_python(*arguments: str, **kwargs: object) -> int:
                    calls.append(arguments)
                    if "--download-only" in arguments:
                        run_dir = weekly_root / self.report_date.isoformat() / "20260824_080039"
                        (run_dir / "原始数据").mkdir(parents=True)
                        if has_marker:
                            (run_dir / "数据准备完成.txt").write_text(
                                "完成\n", encoding="utf-8"
                            )
                    return 0

                with (
                    patch.object(briefing_launcher, "WEEKLY_CHART_ROOT", weekly_root),
                    patch.object(
                        briefing_launcher, "run_python", side_effect=fake_run_python
                    ),
                ):
                    result, run_dir = briefing_launcher.generate_weekly_charts_for_date(
                        self.report_date, suppress_auto_open=True
                    )
                if has_marker:
                    self.assertEqual(result, 0)
                    self.assertEqual(len(calls), 2)
                    self.assertIn("--existing-run-dir", calls[1])
                    self.assertEqual(run_dir, (weekly_root / self.report_date.isoformat() / "20260824_080039").resolve())
                else:
                    self.assertEqual(result, 3)
                    self.assertEqual(len(calls), 1)

    # 验证样例模式绕过正式取材、正式统计与材料检查。
    def test_sample_download_only_bypasses_formal_pipeline(self) -> None:
        with TemporaryDirectory() as folder:
            output_root = Path(folder) / "archive"
            with (
                patch.object(weekly_charts, "prepare_weekly_materials") as prepare,
                patch.object(weekly_charts, "load_weekly_materials") as load,
                patch.object(weekly_charts, "_assemble_weekly_payload") as assemble,
                patch.object(
                    weekly_charts, "check_and_write_weekly_material_status"
                ) as check,
                patch.object(weekly_charts, "generate_weekly_outputs") as generate,
                patch.object(weekly_charts, "open_output_directory") as opener,
            ):
                result = weekly_main(
                    [
                        "--report-date",
                        self.report_date.isoformat(),
                        "--output-root",
                        str(output_root),
                        "--sample",
                        "--download-only",
                    ]
                )

            self.assertEqual(result, 0)
            for mocked in (prepare, load, assemble, check, generate, opener):
                mocked.assert_not_called()
            run_dir = next((output_root / self.report_date.isoformat()).iterdir())
            self.assertFalse((run_dir / "每周图表数据台账.json").exists())
            self.assertFalse((run_dir / "下载与图表复核清单.txt").exists())
            self.assertTrue((run_dir / "数据准备完成.txt").is_file())
            self.assertFalse((run_dir / "仅下载完成.txt").exists())

    # 验证已有目录加仅下载走离线取材与检查，不组装统计也不写台账。
    def test_existing_run_download_only_uses_offline_load_and_check(self) -> None:
        with TemporaryDirectory() as folder:
            archive = Path(folder) / "archive"
            shutil.copytree(self._sample_run_dir() / "原始数据", archive / "原始数据")
            with (
                patch.object(weekly_charts, "prepare_weekly_materials") as prepare,
                patch.object(
                    weekly_charts,
                    "load_weekly_materials",
                    wraps=weekly_charts.load_weekly_materials,
                ) as load,
                patch.object(
                    weekly_charts,
                    "_assemble_weekly_payload",
                    wraps=weekly_charts._assemble_weekly_payload,
                ) as assemble,
                patch.object(
                    weekly_charts,
                    "check_and_write_weekly_material_status",
                    wraps=weekly_charts.check_and_write_weekly_material_status,
                ) as check,
                patch.object(weekly_charts, "generate_weekly_outputs") as generate,
                patch.object(weekly_charts, "open_output_directory") as opener,
            ):
                result = weekly_main(
                    [
                        "--report-date",
                        self.report_date.isoformat(),
                        "--existing-run-dir",
                        str(archive),
                        "--download-only",
                        "--quiet",
                    ]
                )

            self.assertEqual(result, 0)
            prepare.assert_not_called()
            load.assert_called_once_with(self.report_date, archive.resolve())
            assemble.assert_not_called()
            check.assert_called_once()
            generate.assert_not_called()
            opener.assert_not_called()
            self.assertTrue((archive / "数据准备完成.txt").is_file())
            self.assertFalse((archive / "仅下载完成.txt").exists())
            self.assertFalse((archive / "每周图表数据台账.json").exists())
            self.assertFalse((archive / "下载与图表复核清单.txt").exists())

    # 验证取材、统计、状态和出图失败均保留材料并按运行模式写诊断。
    def test_failure_modes_preserve_inputs_and_write_mode_diagnostics(self) -> None:
        # 取材失败：保留已写出的材料，并统一写 生成失败.txt。
        with TemporaryDirectory() as folder:
            output_root = Path(folder) / "archive"

            # 模拟写入部分材料后抛错。
            def fail_prepare(
                report_date: date, run_dir: Path, state: Path, show_browser: bool
            ) -> WeeklyMaterials:
                (run_dir / "原始数据").mkdir(parents=True, exist_ok=True)
                (run_dir / "原始数据" / "kept.xls").write_bytes(b"kept")
                raise WeeklyChartError("取材失败")

            with (
                patch.object(
                    weekly_charts, "prepare_weekly_materials", side_effect=fail_prepare
                ),
                patch.object(
                    weekly_charts, "check_and_write_weekly_material_status", return_value=True
                ),
                patch.object(weekly_charts, "generate_weekly_outputs") as generate,
                patch.object(weekly_charts, "open_output_directory") as opener,
            ):
                result = weekly_main(
                    [
                        "--report-date",
                        self.report_date.isoformat(),
                        "--output-root",
                        str(output_root),
                        "--download-only",
                    ]
                )
            run_dir = next((output_root / self.report_date.isoformat()).iterdir())
            self.assertEqual(result, 3)
            self.assertTrue((run_dir / "原始数据" / "kept.xls").is_file())
            failure_text = (run_dir / "生成失败.txt").read_text(encoding="utf-8")
            self.assertIn("取材失败", failure_text)
            self.assertIn("本次成功文件已保留，下次只补缺失项。", failure_text)
            self.assertFalse((run_dir / "数据准备失败.txt").exists())
            self.assertFalse((run_dir / "数据准备完成.txt").exists())
            generate.assert_not_called()
            opener.assert_not_called()

        # 统计失败：只有出图模式会组装统计，失败统一写 生成失败.txt。
        with TemporaryDirectory() as folder:
            output_root = Path(folder) / "archive"
            materials, _ = self._identified_materials()
            with (
                patch.object(
                    weekly_charts, "prepare_weekly_materials", return_value=materials
                ),
                patch.object(
                    weekly_charts,
                    "_assemble_weekly_payload",
                    side_effect=WeeklyChartError("统计失败"),
                ),
                patch.object(weekly_charts, "generate_weekly_outputs") as generate,
                patch.object(weekly_charts, "open_output_directory") as opener,
            ):
                result = weekly_main(
                    [
                        "--report-date", self.report_date.isoformat(),
                        "--output-root", str(output_root),
                    ]
                )
            run_dir = next((output_root / self.report_date.isoformat()).iterdir())
            self.assertEqual(result, 3)
            self.assertIn("统计失败", (run_dir / "生成失败.txt").read_text(encoding="utf-8"))
            self.assertFalse((run_dir / "数据准备失败.txt").exists())
            self.assertFalse((run_dir / "数据准备完成.txt").exists())
            generate.assert_not_called()
            opener.assert_not_called()

        # 状态检查失败：检查结果已打印过不再重扫，统一写 生成失败.txt 并附加补缺提示。
        with TemporaryDirectory() as folder:
            output_root = Path(folder) / "archive"
            materials, _ = self._identified_materials()
            with (
                patch.object(
                    weekly_charts, "prepare_weekly_materials", return_value=materials
                ),
                patch.object(
                    weekly_charts,
                    "_assemble_weekly_payload",
                    return_value={"week_start": "2026-08-17", "cutoff": "2026-08-23"},
                ),
                patch.object(
                    weekly_charts,
                    "check_and_write_weekly_material_status",
                    return_value=False,
                ) as check,
                patch.object(weekly_charts, "generate_weekly_outputs") as generate,
                patch.object(weekly_charts, "open_output_directory") as opener,
            ):
                result = weekly_main(
                    [
                        "--report-date", self.report_date.isoformat(),
                        "--output-root", str(output_root), "--download-only",
                    ]
                )
            run_dir = next((output_root / self.report_date.isoformat()).iterdir())
            self.assertEqual(result, 3)
            check.assert_called_once_with(self.report_date, run_dir)
            self.assertFalse((run_dir / "每周图表数据台账.json").exists())
            self.assertFalse((run_dir / "下载与图表复核清单.txt").exists())
            failure_text = (run_dir / "生成失败.txt").read_text(encoding="utf-8")
            self.assertIn("材料检查未通过", failure_text)
            self.assertIn("本次成功文件已保留，下次只补缺失项。", failure_text)
            self.assertFalse((run_dir / "数据准备失败.txt").exists())
            self.assertFalse((run_dir / "数据准备完成.txt").exists())
            generate.assert_not_called()
            opener.assert_not_called()

        # 出图失败：准备与 JSON 保留，写生成失败诊断。
        with TemporaryDirectory() as folder:
            output_root = Path(folder) / "archive"
            materials, _ = self._identified_materials()
            with (
                patch.object(
                    weekly_charts, "prepare_weekly_materials", return_value=materials
                ),
                patch.object(
                    weekly_charts,
                    "_assemble_weekly_payload",
                    return_value={"week_start": "2026-08-17", "cutoff": "2026-08-23"},
                ),
                patch.object(
                    weekly_charts,
                    "generate_weekly_outputs",
                    side_effect=WeeklyChartError("出图失败"),
                ),
                patch.object(weekly_charts, "open_output_directory") as opener,
            ):
                result = weekly_main(
                    [
                        "--report-date", self.report_date.isoformat(),
                        "--output-root", str(output_root),
                    ]
                )
            run_dir = next((output_root / self.report_date.isoformat()).iterdir())
            self.assertEqual(result, 3)
            self.assertTrue((run_dir / "每周图表数据台账.json").is_file())
            self.assertTrue((run_dir / "下载与图表复核清单.txt").is_file())
            self.assertIn("出图失败", (run_dir / "生成失败.txt").read_text(encoding="utf-8"))
            self.assertFalse((run_dir / "数据准备失败.txt").exists())
            self.assertFalse((run_dir / "数据准备完成.txt").exists())
            opener.assert_not_called()


class R02MaterialTests(unittest.TestCase):
    report_date = date(2026, 8, 24)
    reviewed_period = (date(2026, 7, 27), date(2026, 7, 31))
    raw_period = (date(2026, 8, 1), date(2026, 8, 23))
    week_start = date(2026, 8, 17)
    city_reviewed_name = "city_daily_weekly_current_calendar_reviewed_2026-07-27_2026-07-31.xls"
    city_raw_name = "city_daily_weekly_current_calendar_raw_2026-08-01_2026-08-23.xls"
    prior_month_name = "city_daily_weekly_prior_full_month_reviewed_2025-08-01_2025-08-31.xls"
    station_name = "四国控站日均原始_2026-08-17_2026-08-23.xls"
    county_name = "区县累计同比_原始_2026-01-01_2026-08-23.xls"
    noise_reviewed_name = "噪声日均值_审核_本年截至末两日前_2026-01-01至2026-08-21.xlsx"
    noise_raw_name = "噪声日均值_原始_本年末两日_2026-08-22至2026-08-23.xlsx"

    # 定位固定周的真实原始材料样本目录。
    def _sample_run_dir(self) -> Path:
        return (
            Path(__file__).resolve().parents[1]
            / "每周图表归档"
            / "2026-08-24"
            / "20260824_080039"
        )

    # 读取固定周材料，供入口交接用例复用。
    def _frozen_materials(self) -> WeeklyMaterials:
        return load_weekly_materials(self.report_date, self._sample_run_dir())

    # 提供六个可识别字段，仅用于验证入口流程。
    def _identified_materials(self) -> tuple[WeeklyMaterials, tuple[object, ...]]:
        values = tuple(object() for _ in range(6))
        return WeeklyMaterials(*values), values

    # 从固定周样本复制真实文件到临时原始数据目录，可跳过指定文件。
    def _copy_sample_raw(self, raw_dir: Path, skip: tuple[str, ...] = ()) -> None:
        raw_dir.mkdir(parents=True, exist_ok=True)
        for source in (self._sample_run_dir() / "原始数据").iterdir():
            if source.is_file() and source.name not in skip and source.name != "手动补数说明.txt":
                shutil.copy2(source, raw_dir / source.name)

    # 构造 2026-08-24 这一期的合法城市快照字典。
    def _city_snapshot_payload(self, effective: bool) -> dict:
        start = self.reviewed_period[0]
        day_count = (self.raw_period[1] - start).days + 1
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
                        "pm25": 12.0, "o3": None, "aqi": 60.0,
                    }
                    for offset in range(day_count)
                }
                for city in CITY_ORDER
            },
        }

    # R02-1：验证自然周、月历、上年全月、区县与噪声起点在各边界日期正确。
    def test_r02_dates_cover_week_calendar_prior_month_and_noise_start(self) -> None:
        cases = (
            (date(2026, 8, 23), date(2026, 8, 16), date(2026, 8, 10)),
            (date(2026, 8, 24), date(2026, 8, 23), date(2026, 8, 17)),
            (date(2026, 1, 1), date(2025, 12, 28), date(2025, 12, 22)),
            (date(2025, 2, 24), date(2025, 2, 23), date(2025, 2, 17)),
            (date(2028, 1, 3), date(2028, 1, 2), date(2027, 12, 27)),
        )
        for report_date, cutoff, week_start in cases:
            with self.subTest(report_date=report_date):
                dates_data = weekly_charts._calculate_weekly_material_dates(report_date)
                self.assertEqual((dates_data.cutoff, dates_data.week_start), (cutoff, week_start))

        leap_dates = weekly_charts._calculate_weekly_material_dates(date(2025, 2, 24))
        self.assertEqual(
            (leap_dates.prior_month_start, leap_dates.prior_month_end),
            (date(2024, 2, 1), date(2024, 2, 29)),
        )

        new_year_items = weekly_charts._build_required_file_list(
            weekly_charts._calculate_weekly_material_dates(date(2026, 1, 1))
        )
        county_file_spec = next(
            file_spec for file_spec in new_year_items if file_spec.material_type == "county_cumulative_yoy"
        )
        self.assertEqual(
            (county_file_spec.start_date, county_file_spec.end_date),
            (date(2025, 1, 1), date(2025, 12, 28)),
        )
        noise_items = [
            file_spec for file_spec in new_year_items
            if file_spec.material_type in {"current_year_noise_reviewed", "last_two_days_noise_raw"}
        ]
        self.assertEqual(
            [(file_spec.material_type, file_spec.start_date, file_spec.end_date) for file_spec in noise_items],
            [
                ("current_year_noise_reviewed", date(2025, 1, 1), date(2025, 12, 26)),
                ("last_two_days_noise_raw", date(2025, 12, 27), date(2025, 12, 28)),
            ],
        )

        early_january_items = weekly_charts._build_required_file_list(
            weekly_charts._calculate_weekly_material_dates(date(2028, 1, 3))
        )
        self.assertEqual(
            [(file_spec.material_type, file_spec.filename, file_spec.start_date, file_spec.end_date)
             for file_spec in early_january_items
             if file_spec.material_type in {"current_year_noise_reviewed", "last_two_days_noise_raw"}],
            [(
                "last_two_days_noise_raw",
                "噪声日均值_原始_本年末两日_2028-01-01至2028-01-02.xlsx",
                date(2028, 1, 1), date(2028, 1, 2),
            )],
        )

    # R02-2：逐项核对两期清单的长短标题、顺序、日期、文件名及说明末句。
    def test_r02_report_list_order_titles_dates_and_guide_text(self) -> None:
        first_expected = [
            ("current_city_daily_raw", "本年城市日均原始（日历图及上周城市图）", "城市日均原始",
             "city_daily_weekly_current_calendar_raw_2026-08-31_2026-09-06.xls",
             date(2026, 8, 31), date(2026, 9, 6)),
            ("prior_year_same_month_city_reviewed", "上年同月完整月份城市日均审核（日历图）", "上年同期审核",
             "city_daily_weekly_prior_full_month_reviewed_2025-09-01_2025-09-30.xls",
             date(2025, 9, 1), date(2025, 9, 30)),
            ("last_week_four_stations_daily", "景德镇四国控站上周日均原始（站点表及距平图）", "四国控站日均",
             "四国控站日均原始_2026-08-31_2026-09-06.xls",
             date(2026, 8, 31), date(2026, 9, 6)),
            ("county_cumulative_yoy", "全省区县累计同比原始（区县累计表）", "区县累计同比",
             "区县累计同比_原始_2026-01-01_2026-09-06.xls",
             date(2026, 1, 1), date(2026, 9, 6)),
            ("current_year_noise_reviewed", "噪声本年审核段", "噪声审核段",
             "噪声日均值_审核_本年截至末两日前_2026-01-01至2026-09-04.xlsx",
             date(2026, 1, 1), date(2026, 9, 4)),
            ("last_two_days_noise_raw", "噪声本年末两日原始段", "噪声原始段",
             "噪声日均值_原始_本年末两日_2026-09-05至2026-09-06.xlsx",
             date(2026, 9, 5), date(2026, 9, 6)),
        ]
        second_expected = [
            ("current_city_daily_reviewed", "本年城市日均审核（日历图上月日期）", "城市日均审核补充",
             "city_daily_weekly_current_calendar_reviewed_2026-08-31_2026-08-31.xls",
             date(2026, 8, 31), date(2026, 8, 31)),
            ("current_city_daily_raw", "本年城市日均原始（日历图及上周城市图）", "城市日均原始",
             "city_daily_weekly_current_calendar_raw_2026-09-01_2026-09-13.xls",
             date(2026, 9, 1), date(2026, 9, 13)),
            ("prior_year_same_month_city_reviewed", "上年同月完整月份城市日均审核（日历图）", "上年同期审核",
             "city_daily_weekly_prior_full_month_reviewed_2025-09-01_2025-09-30.xls",
             date(2025, 9, 1), date(2025, 9, 30)),
            ("last_week_four_stations_daily", "景德镇四国控站上周日均原始（站点表及距平图）", "四国控站日均",
             "四国控站日均原始_2026-09-07_2026-09-13.xls",
             date(2026, 9, 7), date(2026, 9, 13)),
            ("county_cumulative_yoy", "全省区县累计同比原始（区县累计表）", "区县累计同比",
             "区县累计同比_原始_2026-01-01_2026-09-13.xls",
             date(2026, 1, 1), date(2026, 9, 13)),
            ("current_year_noise_reviewed", "噪声本年审核段", "噪声审核段",
             "噪声日均值_审核_本年截至末两日前_2026-01-01至2026-09-11.xlsx",
             date(2026, 1, 1), date(2026, 9, 11)),
            ("last_two_days_noise_raw", "噪声本年末两日原始段", "噪声原始段",
             "噪声日均值_原始_本年末两日_2026-09-12至2026-09-13.xlsx",
             date(2026, 9, 12), date(2026, 9, 13)),
        ]
        for report_date, expected in ((date(2026, 9, 7), first_expected), (date(2026, 9, 14), second_expected)):
            with self.subTest(report_date=report_date):
                dates_data = weekly_charts._calculate_weekly_material_dates(report_date)
                items = weekly_charts._build_required_file_list(dates_data)
                self.assertEqual(
                    [(file_spec.material_type, file_spec.manual_guide_title, file_spec.check_status_title,
                      file_spec.filename, file_spec.start_date, file_spec.end_date) for file_spec in items],
                    expected,
                )
                self.assertEqual(
                    build_required_weekly_report_filenames(report_date),
                    [(row[1], row[3]) for row in expected],
                )

        with TemporaryDirectory() as folder:
            run_dir = Path(folder) / "2026-09-07"
            weekly_charts.write_weekly_manual_input_guide(run_dir, date(2026, 9, 7))
            expected_lines = [
                "每周七图手动补数说明",
                "=" * 30,
                "汇报日：2026-09-07",
                "最近完整自然周截止日：2026-09-06",
                "",
                "自动下载失败时，把手动导出的文件放入本目录，并改成以下精确文件名：",
            ]
            for index, row in enumerate(first_expected, start=1):
                expected_lines.extend([f"{index}. {row[1]}", f"   {row[3]}"])
            expected_lines.extend([
                "",
                "national_stations.json 不是手动恢复的必需文件。",
                "补齐后从 START_BRIEFING 选择“使用已下载/手动补充数据生成每周七图”。",
                "材料检查只核对本目录。离线生成优先使用本期材料，允许按原规则复用同日文件，不登录网站、不重新下载。",
            ])
            guide_text = (run_dir / "原始数据" / "手动补数说明.txt").read_text(encoding="utf-8")
            self.assertEqual(guide_text, "\n".join(expected_lines) + "\n")

    # R02-2：验证指引和检查各只推导一次日期、各只构造一次噪声分段。
    def test_r02_guide_and_check_each_derive_dates_and_noise_once(self) -> None:
        report_date = date(2026, 9, 14)
        with TemporaryDirectory() as folder:
            run_dir = Path(folder) / "run"
            with (
                patch.object(
                    weekly_charts, "_calculate_weekly_material_dates",
                    wraps=weekly_charts._calculate_weekly_material_dates,
                ) as dates_call,
                patch.object(
                    weekly_charts, "build_weekly_noise_report_segments",
                    wraps=weekly_charts.build_weekly_noise_report_segments,
                ) as noise_call,
            ):
                weekly_charts.write_weekly_manual_input_guide(run_dir, report_date)
            self.assertEqual((dates_call.call_count, noise_call.call_count), (1, 1))

            with (
                patch.object(
                    weekly_charts, "_calculate_weekly_material_dates",
                    wraps=weekly_charts._calculate_weekly_material_dates,
                ) as dates_call,
                patch.object(
                    weekly_charts, "build_weekly_noise_report_segments",
                    wraps=weekly_charts.build_weekly_noise_report_segments,
                ) as noise_call,
            ):
                weekly_charts.check_weekly_materials(report_date, run_dir)
            self.assertEqual((dates_call.call_count, noise_call.call_count), (1, 1))

    # R02-3：无快照离线时实际请求的文件名与清单逐项相同，仅多出可选站点名单。
    def test_r02_offline_requests_names_match_report_list(self) -> None:
        expected_names = [
            self.city_reviewed_name,
            self.city_raw_name,
            self.prior_month_name,
            self.station_name,
            self.county_name,
            self.noise_reviewed_name,
            self.noise_raw_name,
        ]
        with TemporaryDirectory() as folder:
            run_dir = Path(folder) / "2026-08-24" / "20260824_120000"
            self._copy_sample_raw(run_dir / "原始数据")
            self.assertFalse(any((run_dir / "原始数据").glob("*快照*.json")))
            with patch.object(
                weekly_charts, "_find_or_reuse_same_day_file",
                wraps=weekly_charts._find_or_reuse_same_day_file,
            ) as finder:
                weekly_charts.load_weekly_materials(self.report_date, run_dir)
            requested = [call.args[1] for call in finder.call_args_list]
            self.assertIn("national_stations.json", requested)
            self.assertEqual(
                [name for name in requested if name != "national_stations.json"],
                expected_names,
            )

    # R02-3：检查不复制同日文件；离线允许复用并复制；跨日文件不可用。
    def test_r02_same_day_reuse_check_and_offline_and_cross_day_unavailable(self) -> None:
        with TemporaryDirectory() as folder:
            root = Path(folder)
            day_dir = root / "2026-08-24"
            run_dir = day_dir / "20260824_120000"
            raw_dir = run_dir / "原始数据"
            self._copy_sample_raw(raw_dir, skip=(self.county_name,))
            sibling_raw = day_dir / "20260824_110000" / "原始数据"
            sibling_raw.mkdir(parents=True)
            shutil.copy2(self._sample_run_dir() / "原始数据" / self.county_name, sibling_raw / self.county_name)
            original_files = {
                path: path.read_bytes() for path in run_dir.rglob("*") if path.is_file()
            }

            first_statuses = check_weekly_materials(self.report_date, run_dir)
            self.assertIn(("区县累计同比", False, raw_dir / self.county_name), first_statuses)
            self.assertFalse((raw_dir / self.county_name).exists())
            self.assertEqual(
                {path: path.read_bytes() for path in run_dir.rglob("*") if path.is_file()},
                original_files,
            )

            materials = weekly_charts.load_weekly_materials(self.report_date, run_dir)
            self.assertTrue((raw_dir / self.county_name).is_file())
            self.assertEqual(materials.county_data.source_file_path, raw_dir / self.county_name)
            after_statuses = check_weekly_materials(self.report_date, run_dir)
            self.assertTrue(all(valid for _, valid, _ in after_statuses))

            cross_day_root = root / "cross"
            cross_run = cross_day_root / "2026-08-24" / "20260824_120000"
            cross_raw = cross_run / "原始数据"
            self._copy_sample_raw(cross_raw, skip=(self.county_name,))
            previous_day_raw = cross_day_root / "2026-08-23" / "20260823_120000" / "原始数据"
            previous_day_raw.mkdir(parents=True)
            shutil.copy2(
                self._sample_run_dir() / "原始数据" / self.county_name,
                previous_day_raw / self.county_name,
            )
            cross_statuses = check_weekly_materials(self.report_date, cross_run)
            self.assertIn(("区县累计同比", False, cross_raw / self.county_name), cross_statuses)
            with self.assertRaisesRegex(WeeklyChartError, self.county_name):
                weekly_charts.load_weekly_materials(self.report_date, cross_run)
            self.assertFalse((cross_raw / self.county_name).exists())

    # R02-4：跨月城市坏快照两行带错、四站坏快照失败、区县缺失仍列后续项，离线被阻断。
    def test_r02_check_and_offline_with_bad_snapshots_and_missing_county(self) -> None:
        bad_effective_name = "本年城市日值有效值台账快照.json"
        station_snapshot_name = "四国控站官方日均台账快照_2026-08-17_2026-08-23.json"
        with TemporaryDirectory() as folder:
            run_dir = Path(folder) / "2026-08-24" / "20260824_120000"
            raw_dir = run_dir / "原始数据"
            raw_dir.mkdir(parents=True)
            bad_effective = raw_dir / bad_effective_name
            bad_effective.write_text("{", encoding="utf-8")
            (raw_dir / "本年城市日值来源层台账快照.json").write_text(
                json.dumps(self._city_snapshot_payload(False)), encoding="utf-8"
            )
            ole_header = bytes.fromhex("D0CF11E0A1B11AE1")
            for name in (self.city_reviewed_name, self.city_raw_name):
                (raw_dir / name).write_bytes(ole_header + b"0" * 1_100)
            station_snapshot = raw_dir / station_snapshot_name
            station_snapshot.write_text("{}", encoding="utf-8")
            for name in (self.prior_month_name, self.noise_reviewed_name, self.noise_raw_name):
                shutil.copy2(self._sample_run_dir() / "原始数据" / name, raw_dir / name)

            with patch.object(
                weekly_charts, "_read_local_city_snapshot",
                wraps=weekly_charts._read_local_city_snapshot,
            ) as snapshot_reader:
                statuses = check_weekly_materials(self.report_date, run_dir)
            self.assertEqual(snapshot_reader.call_count, 1)
            self.assertEqual(len(statuses), 7)

            reviewed_status, raw_status = statuses[0], statuses[1]
            for label, ok, path in (reviewed_status, raw_status):
                self.assertFalse(ok)
                self.assertEqual(path, bad_effective)
                self.assertIn(bad_effective_name, label)
                self.assertIn("Expecting", label)
            self.assertTrue(reviewed_status[0].startswith("城市日均审核补充（"))
            self.assertTrue(raw_status[0].startswith("城市日均原始（"))
            self.assertEqual(statuses[2], ("上年同期审核", True, raw_dir / self.prior_month_name))
            station_status = statuses[3]
            self.assertFalse(station_status[1])
            self.assertEqual(station_status[2], station_snapshot)
            self.assertTrue(station_status[0].startswith("四国控站日均（"))
            self.assertIn(station_snapshot_name, station_status[0])
            self.assertEqual(statuses[4], ("区县累计同比", False, raw_dir / self.county_name))
            self.assertEqual(
                [(label, ok) for label, ok, _ in statuses[5:]],
                [("噪声审核段", True), ("噪声原始段", True)],
            )

            with patch.object(weekly_charts, "parse_city_daily") as parse_city:
                with self.assertRaises(WeeklyChartError) as raised:
                    load_weekly_materials(self.report_date, run_dir)
            self.assertIn(bad_effective_name, str(raised.exception))
            parse_city.assert_not_called()
            self.assertEqual(bad_effective.read_text(encoding="utf-8"), "{")

    # R02-5：正式仅下载缺区县返回 3，真实状态写入与检查各一次，报告和失败文件逐行匹配。
    def test_r02_formal_download_only_missing_county_reports_once(self) -> None:
        materials = self._frozen_materials()
        original_writer = weekly_charts.check_and_write_weekly_material_status
        original_check = weekly_charts.check_weekly_materials
        expected_status_text = (
            "每周七图数据准备情况：\n"
            "\n"
            "[√] 城市日均审核补充\n"
            "[√] 城市日均原始\n"
            "[√] 上年同期审核\n"
            "[√] 四国控站日均\n"
            "[×] 区县累计同比\n"
            "[√] 噪声审核段\n"
            "[√] 噪声原始段\n"
            "\n"
            "数据准备未完成。缺少或无效：区县累计同比。\n"
            "本次成功文件已保留，下次只补缺失项。\n"
        )
        with TemporaryDirectory() as folder:
            output_root = Path(folder) / "archive"

            def prepare_materials(
                report_date: date, run_dir: Path, state: Path, show_browser: bool
            ) -> WeeklyMaterials:
                self._copy_sample_raw(run_dir / "原始数据", skip=(self.county_name,))
                return materials

            stdout = io.StringIO()
            with (
                patch.object(weekly_charts, "prepare_weekly_materials", side_effect=prepare_materials),
                patch.object(weekly_charts, "load_weekly_materials") as load,
                patch.object(
                    weekly_charts, "check_and_write_weekly_material_status", wraps=original_writer
                ) as writer,
                patch.object(weekly_charts, "check_weekly_materials", wraps=original_check) as checker,
                patch.object(weekly_charts, "generate_weekly_outputs") as generate,
                patch.object(weekly_charts, "open_output_directory") as opener,
                redirect_stdout(stdout),
            ):
                result = weekly_main(
                    [
                        "--report-date", self.report_date.isoformat(),
                        "--output-root", str(output_root), "--download-only",
                    ]
                )

            run_dir = next((output_root / self.report_date.isoformat()).iterdir())
            self.assertEqual(result, 3)
            writer.assert_called_once_with(self.report_date, run_dir)
            checker.assert_called_once_with(self.report_date, run_dir)
            load.assert_not_called()
            generate.assert_not_called()
            opener.assert_not_called()
            self.assertIn(expected_status_text.rstrip(), stdout.getvalue())
            self.assertFalse((run_dir / "每周七图数据准备情况.txt").exists())
            self.assertEqual(
                (run_dir / "生成失败.txt").read_text(encoding="utf-8"),
                "WeeklyChartError: 每周七图数据材料检查未通过。\n"
                "本次成功文件已保留，下次只补缺失项。\n",
            )
            self.assertFalse((run_dir / "数据准备失败.txt").exists())
            self.assertFalse((run_dir / "每周图表数据台账.json").exists())
            self.assertFalse((run_dir / "下载与图表复核清单.txt").exists())
            self.assertFalse((run_dir / "数据准备完成.txt").exists())
            self.assertFalse((run_dir / "仅下载完成.txt").exists())

    # R02-6：预放旧报告且取材失败仍补查一次；补查再失败时原错误留文件、第二错误只进 stderr。
    def test_r02_pre_failure_rechecks_once_and_second_error_only_stderr(self) -> None:
        materials, _ = self._identified_materials()
        payload = {"week_start": "2026-08-17", "cutoff": "2026-08-23"}
        with TemporaryDirectory() as folder:
            archive = Path(folder) / "archive"
            (archive / "原始数据").mkdir(parents=True)
            old_report = archive / "每周七图数据准备情况.txt"
            old_report.write_text("旧报告内容", encoding="utf-8")
            with (
                patch.object(weekly_charts, "load_weekly_materials", side_effect=WeeklyChartError("取材失败")),
                patch.object(weekly_charts, "_assemble_weekly_payload", return_value=payload),
                patch.object(
                    weekly_charts, "check_and_write_weekly_material_status",
                    wraps=weekly_charts.check_and_write_weekly_material_status,
                ) as checker,
            ):
                result = weekly_main(
                    [
                        "--report-date", self.report_date.isoformat(),
                        "--existing-run-dir", str(archive), "--download-only", "--quiet",
                    ]
                )
            self.assertEqual(result, 3)
            checker.assert_called_once_with(self.report_date, archive.resolve())
            self.assertEqual(old_report.read_text(encoding="utf-8"), "旧报告内容")
            failure_text = (archive / "生成失败.txt").read_text(encoding="utf-8")
            self.assertIn("WeeklyChartError: 取材失败", failure_text)
            self.assertIn("本次成功文件已保留，下次只补缺失项。", failure_text)
            self.assertFalse((archive / "数据准备失败.txt").exists())
            self.assertFalse((archive / "数据准备完成.txt").exists())

        with TemporaryDirectory() as folder:
            archive = Path(folder) / "archive"
            (archive / "原始数据").mkdir(parents=True)
            (archive / "每周七图数据准备情况.txt").write_text("旧报告内容", encoding="utf-8")
            stderr_stream = io.StringIO()
            with (
                patch.object(weekly_charts, "load_weekly_materials", side_effect=WeeklyChartError("取材失败")),
                patch.object(weekly_charts, "_assemble_weekly_payload", return_value=payload),
                patch.object(
                    weekly_charts, "check_and_write_weekly_material_status",
                    side_effect=RuntimeError("补查失败"),
                ) as checker,
                patch("sys.stderr", stderr_stream),
            ):
                result = weekly_main(
                    [
                        "--report-date", self.report_date.isoformat(),
                        "--existing-run-dir", str(archive), "--download-only", "--quiet",
                    ]
                )
            self.assertEqual(result, 3)
            self.assertEqual(checker.call_count, 1)
            failure_text = (archive / "生成失败.txt").read_text(encoding="utf-8")
            self.assertIn("WeeklyChartError: 取材失败", failure_text)
            self.assertNotIn("补查失败", failure_text)
            self.assertIn("数据材料状态检查失败：补查失败", stderr_stream.getvalue())

    # R02-7：首次检查抛错后补查一次仍返回 3；连续异常不重试；标记失败不再扫描。
    def test_r02_check_exception_recheck_and_marker_failure(self) -> None:
        materials, _ = self._identified_materials()
        payload = {"week_start": "2026-08-17", "cutoff": "2026-08-23"}
        # 首次检查抛错，诊断补查成功仍保留原失败并返回 3。
        with TemporaryDirectory() as folder:
            output_root = Path(folder) / "archive"
            with (
                patch.object(weekly_charts, "prepare_weekly_materials", return_value=materials),
                patch.object(weekly_charts, "_assemble_weekly_payload", return_value=payload),
                patch.object(
                    weekly_charts, "check_and_write_weekly_material_status",
                    side_effect=[WeeklyChartError("首次检查失败"), True],
                ) as checker,
                patch.object(weekly_charts, "generate_weekly_outputs") as generate,
                patch.object(weekly_charts, "open_output_directory") as opener,
            ):
                result = weekly_main(
                    [
                        "--report-date", self.report_date.isoformat(),
                        "--output-root", str(output_root), "--download-only", "--quiet",
                    ]
                )
            run_dir = next((output_root / self.report_date.isoformat()).iterdir())
            self.assertEqual(result, 3)
            self.assertEqual(checker.call_count, 2)
            self.assertIn(
                "WeeklyChartError: 首次检查失败",
                (run_dir / "生成失败.txt").read_text(encoding="utf-8"),
            )
            self.assertFalse((run_dir / "数据准备完成.txt").exists())
            generate.assert_not_called()
            opener.assert_not_called()

        # 首次检查与诊断补查都异常时只调两次，第二异常仅写 stderr。
        with TemporaryDirectory() as folder:
            output_root = Path(folder) / "archive"
            stderr_stream = io.StringIO()
            with (
                patch.object(weekly_charts, "prepare_weekly_materials", return_value=materials),
                patch.object(weekly_charts, "_assemble_weekly_payload", return_value=payload),
                patch.object(
                    weekly_charts, "check_and_write_weekly_material_status",
                    side_effect=[WeeklyChartError("首次检查失败"), RuntimeError("补查失败")],
                ) as checker,
                patch("sys.stderr", stderr_stream),
            ):
                result = weekly_main(
                    [
                        "--report-date", self.report_date.isoformat(),
                        "--output-root", str(output_root), "--download-only", "--quiet",
                    ]
                )
            run_dir = next((output_root / self.report_date.isoformat()).iterdir())
            self.assertEqual(result, 3)
            self.assertEqual(checker.call_count, 2)
            self.assertIn(
                "WeeklyChartError: 首次检查失败",
                (run_dir / "生成失败.txt").read_text(encoding="utf-8"),
            )
            self.assertIn("数据材料状态检查失败：补查失败", stderr_stream.getvalue())

        # 检查成功后写完成标记失败，不再补查，直接写准备失败诊断。
        with TemporaryDirectory() as folder:
            output_root = Path(folder) / "archive"
            stderr_stream = io.StringIO()
            with (
                patch.object(weekly_charts, "prepare_weekly_materials", return_value=materials),
                patch.object(weekly_charts, "_assemble_weekly_payload", return_value=payload),
                patch.object(
                    weekly_charts, "check_and_write_weekly_material_status", return_value=True
                ) as checker,
                patch.object(
                    weekly_charts, "mark_download_preparation_complete",
                    side_effect=OSError("写标记失败"),
                ),
                patch("sys.stderr", stderr_stream),
            ):
                result = weekly_main(
                    [
                        "--report-date", self.report_date.isoformat(),
                        "--output-root", str(output_root), "--download-only", "--quiet",
                    ]
                )
            run_dir = next((output_root / self.report_date.isoformat()).iterdir())
            self.assertEqual(result, 3)
            checker.assert_called_once_with(self.report_date, run_dir)
            failure_text = (run_dir / "生成失败.txt").read_text(encoding="utf-8")
            self.assertIn("写标记失败", failure_text)
            self.assertIn("本次成功文件已保留，下次只补缺失项。", failure_text)
            self.assertFalse((run_dir / "数据准备失败.txt").exists())
            self.assertFalse((run_dir / "数据准备完成.txt").exists())
            self.assertFalse((run_dir / "仅下载完成.txt").exists())

    # R02-8：空状态列表返回 False，报告写“未知材料”。
    def test_r02_empty_status_list_reports_unknown_material(self) -> None:
        with TemporaryDirectory() as folder:
            run_dir = Path(folder) / "run"
            (run_dir / "原始数据").mkdir(parents=True)
            printed: list[str] = []
            with (
                patch.object(weekly_charts, "check_weekly_materials", return_value=[]),
                patch(
                    "jingdezhen_air.workflows.weekly_charts.progress",
                    side_effect=lambda message="", **kwargs: printed.append(message),
                ),
            ):
                complete = check_and_write_weekly_material_status(self.report_date, run_dir)
            self.assertFalse(complete)
            self.assertEqual(
                printed,
                [
                    "\n每周七图数据准备情况：\n\n\n"
                    "数据准备未完成。缺少或无效：未知材料。\n"
                    "本次成功文件已保留，下次只补缺失项。"
                ],
            )
            self.assertFalse((run_dir / "每周七图数据准备情况.txt").exists())



class R03OfficialReportTests(unittest.TestCase):
    report_date = date(2026, 8, 24)

    # 定位固定周的真实原始材料样本目录。
    def _sample_run_dir(self) -> Path:
        return (
            Path(__file__).resolve().parents[1]
            / "每周图表归档"
            / "2026-08-24"
            / "20260824_080039"
        )

    # 从固定周样本复制真实文件到临时原始数据目录。
    def _copy_sample_raw(self, raw_dir: Path) -> None:
        raw_dir.mkdir(parents=True, exist_ok=True)
        for source in (self._sample_run_dir() / "原始数据").iterdir():
            if source.is_file() and source.name != "手动补数说明.txt":
                shutil.copy2(source, raw_dir / source.name)

    # 按材料类型取得共享清单中的规格对象。
    def _file_spec(self, material_type: str):
        dates_data = weekly_charts._calculate_weekly_material_dates(self.report_date)
        return {
            file_spec.material_type: file_spec
            for file_spec in weekly_charts._build_required_file_list(dates_data)
        }[material_type]

    # R03-1：在线上年同月按清单取表，取到最终文件后解析一次并交回路径、来源。
    def test_r03_1_online_prior_city_month_prepares_parsed_report(self) -> None:
        prior_name = "city_daily_weekly_prior_full_month_reviewed_2025-08-01_2025-08-31.xls"
        spec = self._file_spec("prior_year_same_month_city_reviewed")
        self.assertEqual(spec.filename, prior_name)
        sample_path = self._sample_run_dir() / "原始数据" / prior_name
        fixed_audit = {"status": "existing_run_official_file", "source_file": str(sample_path.resolve())}
        with TemporaryDirectory() as folder:
            raw = Path(folder) / "原始数据"
            raw.mkdir(parents=True)
            with patch.object(
                weekly_charts, "acquire_official_report", return_value=(sample_path, fixed_audit)
            ) as acquire:
                result = weekly_charts._prepare_prior_city_month(
                    prior_month_file_spec=spec, raw_dir=raw, show_browser=False,
                    login_state_path=Path(folder) / "state.json")
            self.assertEqual(acquire.call_count, 1)
            kwargs = acquire.call_args.kwargs
            self.assertEqual(kwargs["destination"], raw / spec.filename)
            self.assertEqual(
                kwargs["query"], build_prior_city_month_cache_query(date(2025, 8, 1), date(2025, 8, 31)))
            self.assertEqual(kwargs["category"], "weekly_prior_city_full_month_reviewed")
            kwargs["validator"](sample_path)
            self.assertIsInstance(result, weekly_charts._ParsedOfficialReport)
            self.assertEqual(
                result.parsed_data["景德镇市"][date(2025, 8, 1)],
                {"pm25": 20.0, "o3": 89.0, "aqi": 45.0})
            self.assertEqual(result.source_file_path, sample_path)
            self.assertEqual(result.audit, fixed_audit)

    # R03-2：在线区县按清单取表，返回解析后的四县区行与来源。
    def test_r03_2_online_county_comparison_prepares_parsed_report(self) -> None:
        county_name = "区县累计同比_原始_2026-01-01_2026-08-23.xls"
        spec = self._file_spec("county_cumulative_yoy")
        self.assertEqual(spec.filename, county_name)
        sample_path = self._sample_run_dir() / "原始数据" / county_name
        fixed_audit = {"status": "existing_run_official_file", "source_file": str(sample_path.resolve())}
        with TemporaryDirectory() as folder:
            raw = Path(folder) / "原始数据"
            raw.mkdir(parents=True)
            with patch.object(
                weekly_charts, "acquire_official_report", return_value=(sample_path, fixed_audit)
            ) as acquire:
                result = weekly_charts._prepare_county_comparison(
                    county_file_spec=spec, raw_dir=raw, show_browser=False,
                    login_state_path=Path(folder) / "state.json")
            self.assertEqual(acquire.call_count, 1)
            kwargs = acquire.call_args.kwargs
            self.assertEqual(kwargs["destination"], raw / spec.filename)
            self.assertEqual(
                kwargs["query"], build_county_comparison_cache_query(date(2026, 1, 1), date(2026, 8, 23)))
            self.assertEqual(kwargs["category"], "weekly_county_cumulative_comparison")
            self.assertIs(kwargs["validator"], parse_county_comparison)
            self.assertIsInstance(result, weekly_charts._ParsedOfficialReport)
            rows = result.parsed_data
            self.assertEqual([row["county"] for row in rows], ["浮梁县", "乐平市", "昌江区", "珠山区"])
            first_row = rows[0]
            self.assertEqual(
                {key: first_row[key] for key in (
                    "pm25", "prior_pm25", "pm25_change", "good_rate", "prior_good_rate", "good_change",
                    "pm25_province_rank", "pm25_change_province_rank", "good_province_rank",
                    "good_change_province_rank", "pm25_city_rank", "good_city_rank")},
                {
                    "pm25": 14.4, "prior_pm25": 17.9, "pm25_change": -19.6,
                    "good_rate": 100.0, "prior_good_rate": 97.4, "good_change": 2.6,
                    "pm25_province_rank": 21, "pm25_change_province_rank": 26,
                    "good_province_rank": 1, "good_change_province_rank": 74,
                    "pm25_city_rank": 1, "good_city_rank": 1,
                })
            self.assertEqual(result.source_file_path, sample_path)
            self.assertEqual(result.audit, fixed_audit)

    # R03-3：离线读取即解析两张官方表，返回统一交接对象。
    def test_r03_3_offline_load_parses_official_reports_once(self) -> None:
        prior_name = "city_daily_weekly_prior_full_month_reviewed_2025-08-01_2025-08-31.xls"
        county_name = "区县累计同比_原始_2026-01-01_2026-08-23.xls"
        with TemporaryDirectory() as folder:
            run_dir = Path(folder) / "run"
            raw = run_dir / "原始数据"
            self._copy_sample_raw(raw)
            prior_path = raw / prior_name
            county_path = raw / county_name
            with (
                patch.object(
                    weekly_charts, "parse_city_daily", wraps=weekly_charts.parse_city_daily) as parse_city,
                patch.object(
                    weekly_charts, "parse_county_comparison", wraps=weekly_charts.parse_county_comparison
                ) as parse_county,
            ):
                materials = load_weekly_materials(self.report_date, run_dir)
            self.assertEqual([call.args[0] for call in parse_county.call_args_list], [county_path])
            prior_calls = [call for call in parse_city.call_args_list if call.args[0] == [prior_path]]
            self.assertEqual(len(prior_calls), 1)
            self.assertIsInstance(materials.prior_month_data, weekly_charts._ParsedOfficialReport)
            self.assertIsInstance(materials.county_data, weekly_charts._ParsedOfficialReport)
            self.assertEqual(materials.prior_month_data.source_file_path, prior_path)
            self.assertEqual(materials.county_data.source_file_path, county_path)
            expected_prior_audit = {
                "status": "existing_run_official_file", "source_file": str(prior_path.resolve())}
            expected_county_audit = {
                "status": "existing_run_official_file", "source_file": str(county_path.resolve())}
            self.assertEqual(materials.prior_month_data.audit, expected_prior_audit)
            self.assertEqual(materials.county_data.audit, expected_county_audit)

            prior_path.unlink()
            with self.assertRaisesRegex(WeeklyChartError, prior_name):
                load_weekly_materials(self.report_date, run_dir)

    # R03-4：组装阶段直接使用交接结果，不再打开两张 Excel。
    def test_r03_4_assemble_uses_handoff_without_reading_excel(self) -> None:
        with TemporaryDirectory() as folder:
            run_dir = Path(folder) / "run"
            self._copy_sample_raw(run_dir / "原始数据")
            materials = load_weekly_materials(self.report_date, run_dir)
            with (
                patch.object(weekly_charts, "parse_city_daily", side_effect=AssertionError("组装不得读表")),
                patch.object(
                    weekly_charts, "parse_county_comparison", side_effect=AssertionError("组装不得读表")),
            ):
                payload = _assemble_weekly_payload(
                    dates=materials.dates_data, city=materials.city_daily_data,
                    prior_month=materials.prior_month_data, stations=materials.station_daily_data,
                    county=materials.county_data, noise=materials.noise_data)
            self.assertEqual(payload["county_rows"], materials.county_data.parsed_data)
            self.assertEqual(payload["county_source"], str(materials.county_data.source_file_path))
            self.assertEqual(payload["prior_city_month_cache"], materials.prior_month_data.audit)
            self.assertEqual(payload["county_official_cache"], materials.county_data.audit)
            prior_pm25 = payload["calendar"]["prior_pm25"]
            self.assertEqual(len(prior_pm25), 31)
            self.assertEqual(prior_pm25["2025-08-01"], 20.0)
            self.assertEqual(prior_pm25["2025-08-31"], 15.0)
            self.assertEqual(payload["calendar"]["prior_o3"]["2025-08-01"], 89.0)

    # R03-5：离线坏区县表在 4/5 提前抛出原异常，噪声不再读取，且未追加整月校验。
    def test_r03_5_offline_bad_county_fails_early_without_extra_range_check(self) -> None:
        county_name = "区县累计同比_原始_2026-01-01_2026-08-23.xls"
        with TemporaryDirectory() as folder:
            run_dir = Path(folder) / "run"
            raw = run_dir / "原始数据"
            self._copy_sample_raw(raw)
            with (
                patch.object(
                    weekly_charts, "parse_county_comparison",
                    side_effect=WeeklyChartError("坏表")) as parse_county,
                patch.object(weekly_charts, "_load_weekly_noise") as noise_loader,
            ):
                with self.assertRaises(WeeklyChartError) as raised:
                    load_weekly_materials(self.report_date, run_dir)
            self.assertEqual(str(raised.exception), "坏表")
            self.assertEqual(parse_county.call_args.args[0], raw / county_name)
            noise_loader.assert_not_called()

        with TemporaryDirectory() as folder:
            run_dir = Path(folder) / "run"
            self._copy_sample_raw(run_dir / "原始数据")
            with patch.object(
                weekly_charts, "validate_city_daily_range", wraps=weekly_charts.validate_city_daily_range
            ) as validate:
                load_weekly_materials(self.report_date, run_dir)
            for call in validate.call_args_list:
                bounds = {call.kwargs.get("start_date"), call.kwargs.get("end_date")}
                self.assertNotIn(date(2025, 8, 1), bounds)
                self.assertNotIn(date(2025, 8, 31), bounds)

    # R03-6：归档检查仍独立解析本期材料，删除区县后报缺项且不复制同日文件。
    def test_r03_6_check_stays_independent_and_reports_missing_county(self) -> None:
        city_reviewed_name = "city_daily_weekly_current_calendar_reviewed_2026-07-27_2026-07-31.xls"
        city_raw_name = "city_daily_weekly_current_calendar_raw_2026-08-01_2026-08-23.xls"
        prior_name = "city_daily_weekly_prior_full_month_reviewed_2025-08-01_2025-08-31.xls"
        county_name = "区县累计同比_原始_2026-01-01_2026-08-23.xls"
        with TemporaryDirectory() as folder:
            day_dir = Path(folder) / "2026-08-24"
            run_dir = day_dir / "20260824_120000"
            raw = run_dir / "原始数据"
            self._copy_sample_raw(raw)
            county_path = raw / county_name
            with (
                patch.object(
                    weekly_charts, "parse_city_daily", wraps=weekly_charts.parse_city_daily) as parse_city,
                patch.object(
                    weekly_charts, "parse_county_comparison", wraps=weekly_charts.parse_county_comparison
                ) as parse_county,
            ):
                statuses = check_weekly_materials(self.report_date, run_dir)
            self.assertEqual(
                [(label, valid) for label, valid, _ in statuses],
                [("城市日均审核补充", True), ("城市日均原始", True), ("上年同期审核", True),
                 ("四国控站日均", True), ("区县累计同比", True), ("噪声审核段", True), ("噪声原始段", True)])
            parsed_city_args = [call.args[0] for call in parse_city.call_args_list]
            self.assertIn([raw / city_reviewed_name], parsed_city_args)
            self.assertIn([raw / city_raw_name], parsed_city_args)
            self.assertIn([raw / prior_name], parsed_city_args)
            self.assertEqual([call.args[0] for call in parse_county.call_args_list], [county_path])

            sibling_raw = day_dir / "20260824_110000" / "原始数据"
            sibling_raw.mkdir(parents=True)
            shutil.copy2(county_path, sibling_raw / county_name)
            county_path.unlink()
            statuses_after = check_weekly_materials(self.report_date, run_dir)
            self.assertIn(("区县累计同比", False, raw / county_name), statuses_after)
            self.assertFalse(county_path.exists())


class R04CityDailyTests(unittest.TestCase):
    report_date = date(2026, 8, 24)
    week_start = date(2026, 8, 17)
    reviewed_period = (date(2026, 7, 27), date(2026, 7, 31))
    raw_period = (date(2026, 8, 1), date(2026, 8, 23))

    # 定位固定周的真实原始材料样本目录。
    def _sample_run_dir(self) -> Path:
        return (
            Path(__file__).resolve().parents[1]
            / "每周图表归档"
            / "2026-08-24"
            / "20260824_080039"
        )

    # 从固定周样本复制真实文件到临时原始数据目录，可跳过指定文件。
    def _copy_sample_raw(self, raw_dir: Path, skip: tuple[str, ...] = ()) -> None:
        raw_dir.mkdir(parents=True, exist_ok=True)
        for source in (self._sample_run_dir() / "原始数据").iterdir():
            if source.is_file() and source.name not in skip and source.name != "手动补数说明.txt":
                shutil.copy2(source, raw_dir / source.name)

    # 构造本期合法城市快照，供读取与阻断用例使用。
    def _city_snapshot(self, effective: bool = True, *, omit_week_pm25: bool = False) -> dict:
        start = self.reviewed_period[0]
        end = self.raw_period[1]
        records: dict[str, dict[str, dict[str, float | None]]] = {}
        for city in CITY_ORDER:
            records[city] = {}
            day = start
            while day <= end:
                pm25: float | None = 12.0
                if omit_week_pm25 and city == "景德镇市" and day == self.week_start:
                    pm25 = None
                records[city][day.isoformat()] = {"pm25": pm25, "o3": 60.0, "aqi": 40.0}
                day += timedelta(days=1)
        return {
            "data_type": (
                "weekly_city_daily_effective"
                if effective else "weekly_city_daily_raw_reviewed_source_layers"
            ),
            "reviewed_period": [day.isoformat() for day in self.reviewed_period],
            "raw_period": [day.isoformat() for day in self.raw_period],
            "effective_or_manual_values_applied": effective,
            "records": records,
        }

    # 计算本期日期口径与共享材料清单字典。
    def _dates_and_required_files(self):
        dates_data = weekly_charts._calculate_weekly_material_dates(self.report_date)
        required_file_by_material_type = {
            file_spec.material_type: file_spec
            for file_spec in weekly_charts._build_required_file_list(dates_data)
        }
        return dates_data, required_file_by_material_type

    # R04-1：快照文件名与优先级只认常量，且与实际写出的文件名、数据类型一致。
    def test_r04_1_snapshot_constants_and_priority_list_match_written_files(self) -> None:
        self.assertEqual(
            weekly_charts.CITY_DAILY_EFFECTIVE_SNAPSHOT_FILENAME, "本年城市日值有效值台账快照.json")
        self.assertEqual(
            weekly_charts.CITY_DAILY_SOURCE_LAYER_SNAPSHOT_FILENAME, "本年城市日值来源层台账快照.json")
        self.assertEqual(
            weekly_charts.CITY_DAILY_SNAPSHOT_SPEC_LIST,
            (
                ("本年城市日值有效值台账快照.json", "weekly_city_daily_effective", True),
                ("本年城市日值来源层台账快照.json",
                 "weekly_city_daily_raw_reviewed_source_layers", False),
            ))
        with TemporaryDirectory() as folder:
            root = Path(folder)
            raw_dir = root / "原始数据"
            raw_dir.mkdir()
            corrections = root / "corrections.json"
            overrides = root / "overrides.json"
            corrections.write_text('{"corrections": []}', encoding="utf-8")
            overrides.write_text('{"overrides": []}', encoding="utf-8")
            daily = {
                city: {
                    self.week_start + timedelta(days=index): {
                        "pm25": 10.0, "o3": 80.0, "aqi": 50.0,
                    }
                    for index in range(7)
                }
                for city in CITY_ORDER
            }
            effective_audit = apply_weekly_city_effective_values(
                daily, raw_dir=raw_dir, start_date=self.week_start,
                target_date=self.raw_period[1], reviewed_period=None,
                raw_period=(self.week_start, self.raw_period[1]),
                excel_manual_import={"status": "test", "overrides": []},
                corrections_path=corrections, overrides_path=overrides)
            effective_path = Path(str(effective_audit["effective_snapshot_file"]))
            self.assertEqual(effective_path.name, weekly_charts.CITY_DAILY_EFFECTIVE_SNAPSHOT_FILENAME)
            self.assertEqual(
                json.loads(effective_path.read_text(encoding="utf-8"))["data_type"],
                "weekly_city_daily_effective")

            day = date(2026, 8, 20)
            downloaded = root / "downloaded.xls"
            downloaded.write_bytes(b"x")
            stations = [{"code": "001", "name": "站A"}]

            def fake_parse(paths):
                return {
                    city: {day: {"pm25": 12.0, "o3": 70.0, "aqi": 40.0}}
                    for city in CITY_ORDER
                }

            with patch.object(weekly_charts, "parse_city_daily", side_effect=fake_parse):
                _, _, source_audit = prepare_city_daily_from_ledger(
                    ledger_path=root / "city.json", raw_dir=raw_dir, reviewed_period=None,
                    raw_period=(day, day), downloader=lambda *_: (downloaded, stations))
            source_path = Path(str(source_audit["snapshot_file"]))
            self.assertEqual(source_path.name, weekly_charts.CITY_DAILY_SOURCE_LAYER_SNAPSHOT_FILENAME)
            self.assertEqual(
                json.loads(source_path.read_text(encoding="utf-8"))["data_type"],
                "weekly_city_daily_raw_reviewed_source_layers")

    # R04-2：快照读取不跑排名，排名只在组装发生一次，坏快照仍阻断 Excel 回退。
    def test_r04_2_snapshot_read_skips_ranking_and_bad_snapshot_blocks_excel(self) -> None:
        dates_data, required_file_by_material_type = self._dates_and_required_files()
        with TemporaryDirectory() as folder:
            run_dir = Path(folder) / "run"
            raw_dir = run_dir / "原始数据"
            raw_dir.mkdir(parents=True)
            effective_path = raw_dir / weekly_charts.CITY_DAILY_EFFECTIVE_SNAPSHOT_FILENAME
            effective_path.write_text(json.dumps(self._city_snapshot(True)), encoding="utf-8")

            with patch.object(
                weekly_charts, "calculate_city_daily_ranks_and_weekly_means",
                side_effect=AssertionError("读取快照不得跑统计"),
            ):
                result = weekly_charts._load_current_city_daily(
                    dates_data=dates_data,
                    required_file_by_material_type=required_file_by_material_type,
                    run_dir=run_dir)
            self.assertEqual(result.data["景德镇市"][self.week_start]["pm25"], 12.0)
            self.assertEqual(result.audit["status"], "existing_run_effective_snapshot")

            self._copy_sample_raw(raw_dir)
            with patch.object(
                weekly_charts, "calculate_city_daily_ranks_and_weekly_means",
                wraps=weekly_charts.calculate_city_daily_ranks_and_weekly_means,
            ) as ranks:
                materials = load_weekly_materials(self.report_date, run_dir)
                self.assertEqual(ranks.call_count, 0)
                _assemble_weekly_payload(
                    dates=materials.dates_data, city=materials.city_daily_data,
                    prior_month=materials.prior_month_data, stations=materials.station_daily_data,
                    county=materials.county_data, noise=materials.noise_data)
                self.assertEqual(ranks.call_count, 1)

            snapshot_data = json.loads(effective_path.read_text(encoding="utf-8"))
            snapshot_data["records"]["景德镇市"][self.week_start.isoformat()]["pm25"] = None
            effective_path.write_text(json.dumps(snapshot_data), encoding="utf-8")
            with patch.object(weekly_charts, "parse_city_daily") as parse_city:
                with self.assertRaises(WeeklyChartError) as raised:
                    load_weekly_materials(self.report_date, run_dir)
            self.assertIn("PM2.5", str(raised.exception))
            self.assertIn(weekly_charts.CITY_DAILY_EFFECTIVE_SNAPSHOT_FILENAME, str(raised.exception))
            parse_city.assert_not_called()

    # R04-3：离线 Excel 走共享清单文件名，审计来源顺序一致。
    def test_r04_3_offline_excel_uses_shared_report_filenames(self) -> None:
        _, required_file_by_material_type = self._dates_and_required_files()
        reviewed_name = required_file_by_material_type["current_city_daily_reviewed"].filename
        raw_name = required_file_by_material_type["current_city_daily_raw"].filename
        self.assertEqual(
            reviewed_name, "city_daily_weekly_current_calendar_reviewed_2026-07-27_2026-07-31.xls")
        self.assertEqual(
            raw_name, "city_daily_weekly_current_calendar_raw_2026-08-01_2026-08-23.xls")
        with TemporaryDirectory() as folder:
            run_dir = Path(folder) / "run"
            raw_dir = run_dir / "原始数据"
            self._copy_sample_raw(raw_dir)
            with patch.object(
                weekly_charts, "_find_or_reuse_same_day_file",
                wraps=weekly_charts._find_or_reuse_same_day_file,
            ) as finder:
                materials = load_weekly_materials(self.report_date, run_dir)
            requested = [call.args[1] for call in finder.call_args_list]
            city_requested = [name for name in requested if name in {reviewed_name, raw_name}]
            self.assertEqual(city_requested, [reviewed_name, raw_name])
            self.assertEqual(materials.city_daily_data.audit, {
                "status": "existing_run_official_files",
                "source_files": [
                    str((raw_dir / reviewed_name).resolve()),
                    str((raw_dir / raw_name).resolve()),
                ],
            })

    # R04-4：同日复用探针不跑排名；只覆盖 3 天的候选被拒绝且不复制。
    def test_r04_4_same_day_probe_uses_week_pm25_not_ranking(self) -> None:
        _, required_file_by_material_type = self._dates_and_required_files()
        raw_name = required_file_by_material_type["current_city_daily_raw"].filename
        with TemporaryDirectory() as folder:
            day_dir = Path(folder) / "2026-08-24"
            run_dir = day_dir / "20260824_120000"
            raw_dir = run_dir / "原始数据"
            self._copy_sample_raw(raw_dir, skip=(raw_name,))
            sibling_raw = day_dir / "20260824_110000" / "原始数据"
            sibling_raw.mkdir(parents=True)
            shutil.copy2(self._sample_run_dir() / "原始数据" / raw_name, sibling_raw / raw_name)
            with patch.object(
                weekly_charts, "calculate_city_daily_ranks_and_weekly_means",
                side_effect=AssertionError("探针不得跑统计"),
            ):
                materials = load_weekly_materials(self.report_date, run_dir)
            self.assertTrue((raw_dir / raw_name).is_file())
            self.assertEqual(materials.city_daily_data.audit["status"], "existing_run_official_files")

        with TemporaryDirectory() as folder:
            day_dir = Path(folder) / "2026-08-24"
            run_dir = day_dir / "20260824_120000"
            raw_dir = run_dir / "原始数据"
            self._copy_sample_raw(raw_dir, skip=(raw_name,))
            sibling_raw = day_dir / "20260824_110000" / "原始数据"
            sibling_raw.mkdir(parents=True)
            shutil.copy2(self._sample_run_dir() / "原始数据" / raw_name, sibling_raw / raw_name)
            partial = {
                city: {
                    self.week_start + timedelta(days=index): {
                        "pm25": 10.0, "o3": 80.0, "aqi": 50.0,
                    }
                    for index in range(3)
                }
                for city in CITY_ORDER
            }
            with patch.object(weekly_charts, "parse_city_daily", side_effect=lambda paths: partial):
                with self.assertRaisesRegex(WeeklyChartError, raw_name):
                    load_weekly_materials(self.report_date, run_dir)
            self.assertFalse((raw_dir / raw_name).exists())
            self.assertTrue((sibling_raw / raw_name).is_file())

    # R04-5：在线审计保持 13 键及固定键序，重复赋值消除后有效值路径仍一致。
    def test_r04_5_online_audit_key_order_and_single_effective_file_key(self) -> None:
        with TemporaryDirectory() as folder:
            root = Path(folder)
            raw_dir = root / "原始数据"
            raw_dir.mkdir()
            daily = {"景德镇市": {self.raw_period[1]: {"pm25": 6.0, "o3": 50.0, "aqi": 25.0}}}
            stations = [{"code": "001", "name": "站A"}]
            base_audit = {
                "status": "reused_long_term_ledger",
                "ledger_file": "ledger.json",
                "snapshot_file": "source.json",
                "missing_ranges": {"reviewed": [], "raw": []},
                "downloaded_files": [],
                "updates": [],
                "uses_excel_manual_effective": False,
                "uses_json_manual_corrections": False,
            }
            effective_audit = {
                "effective_snapshot_file": "effective.json",
                "uses_excel_manual_effective": True,
                "uses_json_manual_corrections": True,
                "applied_correction_count": 0,
                "applied_excel_override_count": 0,
                "excel_import_status": "none",
            }
            ledger_excel = root / "ledger.xlsx"
            with (
                patch.object(
                    weekly_charts, "import_excel_manual_overrides",
                    return_value={"status": "none", "overrides": []}) as import_manual,
                patch.object(
                    weekly_charts, "prepare_city_daily_from_ledger",
                    return_value=(daily, stations, dict(base_audit))) as prepare_ledger,
                patch.object(
                    weekly_charts, "apply_weekly_city_effective_values",
                    return_value=dict(effective_audit)) as apply_effective,
                patch.object(
                    weekly_charts, "export_city_daily_excel_view",
                    return_value=ledger_excel) as export_view,
            ):
                result, returned_stations = weekly_charts._prepare_current_city_daily(
                    calendar_raw=self.raw_period, calendar_reviewed=self.reviewed_period,
                    calendar_start=self.reviewed_period[0], cutoff=self.raw_period[1],
                    raw_dir=raw_dir, show_browser=False, login_state_path=root / "state.json")
            expected_keys = [
                "status", "ledger_file", "snapshot_file", "missing_ranges", "downloaded_files",
                "updates", "uses_excel_manual_effective", "uses_json_manual_corrections",
                "effective_snapshot_file", "applied_correction_count", "applied_excel_override_count",
                "excel_import_status", "ledger_excel",
            ]
            self.assertEqual(list(result.audit.keys()), expected_keys)
            self.assertEqual(result.audit["effective_snapshot_file"], "effective.json")
            self.assertEqual(result.data, daily)
            self.assertEqual(returned_stations, stations)
            import_manual.assert_called_once()
            prepare_ledger.assert_called_once()
            apply_effective.assert_called_once()
            export_view.assert_called_once()

    # R04-6：登录状态路径传到下载回调，审核段和原始段分别使用 verity_state 1/0。
    def test_r04_6_login_state_path_reaches_city_download(self) -> None:
        with TemporaryDirectory() as folder:
            root = Path(folder)
            raw_dir = root / "原始数据"
            raw_dir.mkdir()
            day = date(2026, 8, 1)
            downloaded = root / "downloaded.xls"
            downloaded.write_bytes(b"x")
            stations = [{"code": "001", "name": "站A"}]
            login_state_path = root / "login_state.json"
            calls: list[dict[str, object]] = []

            def fake_download(**kwargs):
                calls.append(kwargs)
                return downloaded, stations

            def fake_parse(paths):
                return {
                    city: {day: {"pm25": 10.0, "o3": 80.0, "aqi": 50.0}}
                    for city in CITY_ORDER
                }

            with (
                patch.object(weekly_charts, "CITY_DAILY_LEDGER_PATH", root / "city.json"),
                patch.object(
                    weekly_charts, "import_excel_manual_overrides",
                    return_value={"status": "none", "overrides": []}),
                patch.object(
                    weekly_charts, "export_city_daily_excel_view", return_value=root / "ledger.xlsx"),
                patch.object(
                    weekly_charts, "apply_weekly_city_effective_values",
                    return_value={"effective_snapshot_file": "effective.json"}),
                patch.object(weekly_charts, "missing_city_daily_dates", side_effect=[[day], [day]]),
                patch.object(weekly_charts, "parse_city_daily", side_effect=fake_parse),
                patch.object(weekly_charts, "download_city_daily_data", side_effect=fake_download),
            ):
                weekly_charts._prepare_current_city_daily(
                    calendar_raw=(day, day), calendar_reviewed=(day, day), calendar_start=day,
                    cutoff=day, raw_dir=raw_dir, show_browser=False, login_state_path=login_state_path)
            self.assertEqual(len(calls), 2)
            self.assertEqual([call["verity_state"] for call in calls], ["1", "0"])
            self.assertTrue(all(call["state_path"] == login_state_path for call in calls))
            self.assertEqual(
                [call["file_tag"] for call in calls], ["weekly_missing_reviewed", "weekly_missing_raw"])


class R05StationDailyTests(unittest.TestCase):
    report_date = date(2026, 8, 24)
    week_start = date(2026, 8, 17)
    cutoff = date(2026, 8, 23)

    # 定位固定周的真实样本原始数据目录。
    def _sample_raw_dir(self) -> Path:
        return (Path(__file__).resolve().parents[1] / "每周图表归档" / "2026-08-24"
                / "20260824_080039" / "原始数据")

    # R05-1：在线下载只解析一次，台账入账直接使用回调交回的站日数据。
    def test_online_station_download_parses_file_once_and_returns_report(self) -> None:
        sample_raw_dir = self._sample_raw_dir()
        sample_file = sample_raw_dir / "四国控站日均原始_2026-08-17_2026-08-23.xls"
        station_list = json.loads(
            (sample_raw_dir / "national_stations.json").read_text(encoding="utf-8"))["stations"]
        with TemporaryDirectory() as folder:
            root = Path(folder)
            raw = root / "原始数据"
            raw.mkdir()
            project_dir = root / "project"
            project_dir.mkdir()
            output_root = root / "history"
            output_root.mkdir()
            ledger_path = root / "station_daily.json"

            def fake_download(**kwargs):
                shutil.copy2(sample_file, kwargs["output_path"])
                return kwargs["output_path"]

            with (
                patch.object(weekly_charts, "STATION_DAILY_LEDGER_PATH", ledger_path),
                patch.object(weekly_charts, "OUTPUT_ROOT", output_root),
                patch.object(weekly_charts, "PROJECT", project_dir),
                patch.object(weekly_charts, "download_text_report", side_effect=fake_download),
                patch.object(weekly_charts, "export_station_daily_workbook"),
                patch.object(weekly_charts, "parse_station_daily",
                             wraps=weekly_charts.parse_station_daily) as parse_station,
                patch.object(weekly_charts, "validate_station_daily_range",
                             wraps=weekly_charts.validate_station_daily_range) as validate_range,
                patch.object(weekly_charts, "validate_station_daily_coverage",
                             wraps=weekly_charts.validate_station_daily_coverage) as validate_coverage,
            ):
                result = weekly_charts._prepare_weekly_station_daily(
                    cutoff=self.cutoff, national_stations=station_list, raw_dir=raw,
                    show_browser=False, login_state_path=root / "unused-state.json",
                    week_start=self.week_start)
            self.assertEqual(parse_station.call_count, 1)
            self.assertEqual(validate_range.call_count, 1)
            self.assertEqual(validate_coverage.call_count, 2)
            self.assertEqual(result.data["部陶研所"][self.week_start], 6.0)
            self.assertEqual(result.data["兽医站"][self.cutoff], 5.0)
            self.assertEqual(result.audit["status"], "downloaded_missing_ranges")
            self.assertEqual(result.audit["updates"][0]["inserted"], 28)
            downloaded = raw / "四国控站日均原始_2026-08-17_2026-08-23.xls"
            self.assertEqual(result.audit["downloaded_files"], [str(downloaded.resolve())])
            snapshot_path = raw / weekly_charts.build_station_daily_snapshot_filename(
                self.week_start, self.cutoff)
            snapshot = json.loads(snapshot_path.read_text(encoding="utf-8"))
            self.assertEqual(snapshot["data_type"], weekly_charts.STATION_DAILY_SNAPSHOT_DATA_TYPE)

    # R05-2：坏下载文件删除并只重试一次；持续坏文件报错且不残留坏文件。
    def test_bad_station_download_file_is_deleted_before_single_retry(self) -> None:
        sample_raw_dir = self._sample_raw_dir()
        sample_file = sample_raw_dir / "四国控站日均原始_2026-08-17_2026-08-23.xls"
        sample_bytes = sample_file.read_bytes()
        station_list = json.loads(
            (sample_raw_dir / "national_stations.json").read_text(encoding="utf-8"))["stations"]
        with TemporaryDirectory() as folder:
            root = Path(folder)
            raw = root / "原始数据"
            raw.mkdir()
            project_dir = root / "project"
            project_dir.mkdir()
            output_root = root / "history"
            output_root.mkdir()
            attempt_count = 0

            def fake_download(**kwargs):
                nonlocal attempt_count
                attempt_count += 1
                output_path = kwargs["output_path"]
                if attempt_count == 1:
                    output_path.write_bytes(b"not-excel")
                else:
                    shutil.copy2(sample_file, output_path)
                return output_path

            with (
                patch.object(weekly_charts, "STATION_DAILY_LEDGER_PATH",
                             root / "station_daily.json"),
                patch.object(weekly_charts, "OUTPUT_ROOT", output_root),
                patch.object(weekly_charts, "PROJECT", project_dir),
                patch.object(weekly_charts, "download_text_report",
                             side_effect=fake_download) as download,
                patch.object(weekly_charts, "export_station_daily_workbook"),
                patch("time.sleep"),
            ):
                result = weekly_charts._prepare_weekly_station_daily(
                    cutoff=self.cutoff, national_stations=station_list, raw_dir=raw,
                    show_browser=False, login_state_path=root / "unused-state.json",
                    week_start=self.week_start)
            self.assertEqual(download.call_count, 2)
            self.assertEqual(attempt_count, 2)
            self.assertEqual(result.audit["status"], "downloaded_missing_ranges")
            downloaded = raw / "四国控站日均原始_2026-08-17_2026-08-23.xls"
            self.assertEqual(downloaded.read_bytes(), sample_bytes)

        with TemporaryDirectory() as folder:
            root = Path(folder)
            raw = root / "原始数据"
            raw.mkdir()
            project_dir = root / "project"
            project_dir.mkdir()
            output_root = root / "history"
            output_root.mkdir()
            attempt_count = 0

            def always_bad_download(**kwargs):
                nonlocal attempt_count
                attempt_count += 1
                kwargs["output_path"].write_bytes(b"not-excel")
                return kwargs["output_path"]

            with (
                patch.object(weekly_charts, "STATION_DAILY_LEDGER_PATH",
                             root / "station_daily.json"),
                patch.object(weekly_charts, "OUTPUT_ROOT", output_root),
                patch.object(weekly_charts, "PROJECT", project_dir),
                patch.object(weekly_charts, "download_text_report",
                             side_effect=always_bad_download) as bad_download,
                patch.object(weekly_charts, "export_station_daily_workbook"),
                patch("time.sleep"),
            ):
                with self.assertRaisesRegex(WeeklyChartError, "已删除错误文件"):
                    weekly_charts._prepare_weekly_station_daily(
                        cutoff=self.cutoff, national_stations=station_list, raw_dir=raw,
                        show_browser=False, login_state_path=root / "unused-state.json",
                        week_start=self.week_start)
            self.assertEqual(bad_download.call_count, 2)
            self.assertEqual(attempt_count, 2)
            self.assertFalse((raw / "四国控站日均原始_2026-08-17_2026-08-23.xls").exists())

    # R05-3：台账入账前核对回调返回数据的日期覆盖，不重读文件。
    def test_station_ledger_checks_returned_coverage_without_reparsing(self) -> None:
        station_daily_data = {
            station: {self.week_start + timedelta(days=index): 20.0 for index in range(7)}
            for station in TARGET_STATIONS
        }
        station_daily_data["部陶研所"].pop(date(2026, 8, 20))
        download_result = weekly_charts._StationDownloadResult(
            file_path=Path("unused.xls"), station_daily_data=station_daily_data)
        with TemporaryDirectory() as folder:
            root = Path(folder)
            raw_dir = root / "原始数据"
            raw_dir.mkdir()
            ledger_path = root / "station_daily.json"
            with patch.object(weekly_charts, "parse_station_daily",
                              side_effect=AssertionError("不得重读文件")) as parse_station:
                with self.assertRaisesRegex(WeeklyChartError, "部陶研所/2026-08-20"):
                    prepare_station_daily_from_ledger(
                        ledger_path=ledger_path, raw_dir=raw_dir, start_date=self.week_start,
                        end_date=self.cutoff, downloader=lambda *_: download_result)
            parse_station.assert_not_called()
            self.assertFalse(ledger_path.exists())

    # R05-4：本期快照读取只做周值校验，不生成周统计。
    def test_station_snapshot_read_validates_week_without_building_payload(self) -> None:
        sample_rows = parse_station_daily(
            self._sample_raw_dir() / "四国控站日均原始_2026-08-17_2026-08-23.xls")
        records = {
            station: {day.isoformat(): value for day, value in station_rows.items()}
            for station, station_rows in sample_rows.items()
        }
        snapshot_payload = {
            "data_type": weekly_charts.STATION_DAILY_SNAPSHOT_DATA_TYPE,
            "start_date": self.week_start.isoformat(),
            "end_date": self.cutoff.isoformat(),
            "records": records,
        }
        with TemporaryDirectory() as folder:
            snapshot_path = Path(folder) / "station_snapshot.json"
            snapshot_path.write_text(
                json.dumps(snapshot_payload, ensure_ascii=False), encoding="utf-8")
            with (
                patch.object(weekly_charts, "build_station_week_payload",
                             side_effect=AssertionError("快照读取不得生成周统计")) as build_payload,
                patch.object(weekly_charts, "validate_station_week_has_daily_pm25",
                             wraps=weekly_charts.validate_station_week_has_daily_pm25) as validate_week,
            ):
                result = weekly_charts.read_station_daily_run_snapshot(
                    snapshot_path, start_date=self.week_start, end_date=self.cutoff)
            self.assertEqual(result["部陶研所"][self.week_start], 6.0)
            self.assertEqual(validate_week.call_count, 1)
            build_payload.assert_not_called()

            for station in TARGET_STATIONS:
                records[station][date(2026, 8, 19).isoformat()] = None
            snapshot_path.write_text(
                json.dumps(snapshot_payload, ensure_ascii=False), encoding="utf-8")
            with self.assertRaises(WeeklyChartError) as raised:
                weekly_charts.read_station_daily_run_snapshot(
                    snapshot_path, start_date=self.week_start, end_date=self.cutoff)
            message = str(raised.exception)
            self.assertIn("2026-08-19", message)
            self.assertIn("四个国控站均无有效", message)
            self.assertIn(snapshot_path.name, message)

    # R05-5：离线读取使用本周必备 Excel 对照表文件名与共享快照文件名。
    def test_offline_station_read_uses_spec_and_shared_snapshot_filename(self) -> None:
        dates_data = weekly_charts._calculate_weekly_material_dates(self.report_date)
        required_file_by_material_type = {
            file_spec.material_type: file_spec
            for file_spec in weekly_charts._build_required_file_list(dates_data)
        }
        station_file_spec = required_file_by_material_type["last_week_four_stations_daily"]
        self.assertEqual(
            station_file_spec.filename, "四国控站日均原始_2026-08-17_2026-08-23.xls")
        sample_file = self._sample_raw_dir() / station_file_spec.filename
        with TemporaryDirectory() as folder:
            run_dir = Path(folder) / "run"
            raw_dir = run_dir / "原始数据"
            raw_dir.mkdir(parents=True)
            shutil.copy2(sample_file, raw_dir / station_file_spec.filename)
            result = weekly_charts._load_weekly_station_daily(
                station_file_spec=station_file_spec, run_dir=run_dir)
            self.assertEqual(result.data["部陶研所"][self.week_start], 6.0)
            self.assertEqual(result.audit, {
                "status": "existing_run_official_file",
                "source_file": str((raw_dir / station_file_spec.filename).resolve()),
            })
            snapshot_path = raw_dir / weekly_charts.build_station_daily_snapshot_filename(
                self.week_start, self.cutoff)
            snapshot_rows = parse_station_daily(sample_file)
            snapshot = {
                "data_type": weekly_charts.STATION_DAILY_SNAPSHOT_DATA_TYPE,
                "start_date": self.week_start.isoformat(),
                "end_date": self.cutoff.isoformat(),
                "records": {
                    station: {day.isoformat(): value for day, value in rows.items()}
                    for station, rows in snapshot_rows.items()
                },
            }
            snapshot_path.write_text(json.dumps(snapshot, ensure_ascii=False), encoding="utf-8")
            snapshot_result = weekly_charts._load_weekly_station_daily(
                station_file_spec=station_file_spec, run_dir=run_dir)
            self.assertEqual(snapshot_result.data["部陶研所"][self.week_start], 6.0)
            self.assertEqual(snapshot_result.audit, {
                "status": "existing_run_local_snapshot",
                "snapshot_file": str(snapshot_path.resolve()),
            })

    # R05-6：登录状态路径传给四站下载。
    def test_prepare_station_daily_passes_login_state_path_to_download(self) -> None:
        sample_raw_dir = self._sample_raw_dir()
        sample_file = sample_raw_dir / "四国控站日均原始_2026-08-17_2026-08-23.xls"
        station_list = json.loads(
            (sample_raw_dir / "national_stations.json").read_text(encoding="utf-8"))["stations"]
        state_path = Path("unused-state.json")
        with TemporaryDirectory() as folder:
            root = Path(folder)
            raw = root / "原始数据"
            raw.mkdir()
            project_dir = root / "project"
            project_dir.mkdir()
            output_root = root / "history"
            output_root.mkdir()
            calls: list[dict[str, object]] = []

            def fake_download(**kwargs):
                calls.append(kwargs)
                shutil.copy2(sample_file, kwargs["output_path"])
                return kwargs["output_path"]

            with (
                patch.object(weekly_charts, "STATION_DAILY_LEDGER_PATH",
                             root / "station_daily.json"),
                patch.object(weekly_charts, "OUTPUT_ROOT", output_root),
                patch.object(weekly_charts, "PROJECT", project_dir),
                patch.object(weekly_charts, "download_text_report", side_effect=fake_download),
                patch.object(weekly_charts, "export_station_daily_workbook"),
            ):
                result = weekly_charts._prepare_weekly_station_daily(
                    cutoff=self.cutoff, national_stations=station_list, raw_dir=raw,
                    show_browser=False, login_state_path=state_path, week_start=self.week_start)
            self.assertEqual(len(calls), 1)
            self.assertEqual(calls[0]["state_path"], state_path)
            self.assertEqual(calls[0]["start_date"], self.week_start)
            self.assertEqual(calls[0]["end_date"], self.cutoff)
            self.assertEqual(calls[0]["verity_state"], "0")
            self.assertEqual(result.audit["status"], "downloaded_missing_ranges")


class R06NoiseTests(unittest.TestCase):
    cutoff = date(2026, 8, 23)

    # R06-1：noise_site_checks 按固定站点顺序输出，且单站缺测从该站分母剔除。
    def test_noise_site_checks_key_order_is_deterministic(self) -> None:
        rows = complete_noise_rows(self.cutoff)
        rates, checks = calculate_noise_rates(rows, cutoff=self.cutoff)
        self.assertEqual(
            list(checks),
            ["珠山区新厂街道", "珠山区里村街道", "珠山区新村街道",
             "昌江区西郊街道", "昌江区新枫街道", "昌江区高新区", "景兴大道"],
        )
        west = checks["昌江区西郊街道"]
        self.assertEqual(west["累计日历天数"], 235)
        self.assertEqual(west["有效天数"], 235)
        self.assertAlmostEqual(rates["高新区"], 100.0)

        rows_with_missing = [
            row for row in rows
            if not (row["时间"] == "2026-01-02" and row["站点"] == "昌江区西郊街道")
        ]
        _, missing_checks = calculate_noise_rates(rows_with_missing, cutoff=self.cutoff)
        self.assertEqual(list(missing_checks)[3], "昌江区西郊街道")
        self.assertEqual(missing_checks["昌江区西郊街道"]["缺测天数"], 1)
        self.assertEqual(missing_checks["昌江区西郊街道"]["缺测日期"], ["2026-01-02"])
        self.assertEqual(missing_checks["昌江区西郊街道"]["计算分母天数"], 234)
        self.assertEqual(missing_checks["昌江区西郊街道"]["记录天数"], 234)

    # R06-2：单日缺 1 站放行并记录缺测，缺 2 站直接报错。
    def test_validate_noise_coverage_allows_one_missing_and_blocks_two(self) -> None:
        cutoff = date(2026, 1, 3)
        rows = complete_noise_rows(cutoff)
        self.assertEqual(weekly_charts.validate_noise_coverage(rows, start=date(2026, 1, 1), end=cutoff), {})
        one_missing = [
            row for row in rows
            if not (row["时间"] == "2026-01-02" and row["站点"] == "昌江区高新区")
        ]
        missing_by_day = weekly_charts.validate_noise_coverage(
            one_missing, start=date(2026, 1, 1), end=cutoff)
        self.assertEqual(missing_by_day, {date(2026, 1, 2): ["昌江区高新区"]})
        two_missing = [
            row for row in rows
            if not (row["时间"] == "2026-01-03" and row["站点"] in {"昌江区高新区", "景兴大道"})
        ]
        with self.assertRaisesRegex(WeeklyChartError, "2026-01-03"):
            weekly_charts.validate_noise_coverage(two_missing, start=date(2026, 1, 1), end=cutoff)

    # R06-3：合并时原始段覆盖审核段，并按时间与站点排序。
    def test_merge_noise_records_raw_overrides_reviewed(self) -> None:
        reviewed_record_list = [
            {"站点": "珠山区新厂街道", "时间": "2026-08-21", "Ln(dB)": 60.0, "source": "本年审核（截止日前两日以前）"},
            {"站点": "昌江区高新区", "时间": "2026-08-22", "Ln(dB)": 61.0, "source": "本年审核（截止日前两日以前）"},
        ]
        raw_record_list = [
            {"站点": "昌江区高新区", "时间": "2026-08-22", "Ln(dB)": 43.0, "source": "本年原始（截止日最近两日）"},
            {"站点": "珠山区新厂街道", "时间": "2026-08-23", "Ln(dB)": 44.0, "source": "本年原始（截止日最近两日）"},
        ]
        merged = weekly_charts.merge_noise_records(reviewed_record_list, raw_record_list)
        self.assertEqual(
            [(row["时间"], row["站点"], row["Ln(dB)"], row["source"]) for row in merged],
            [
                ("2026-08-21", "珠山区新厂街道", 60.0, "本年审核（截止日前两日以前）"),
                ("2026-08-22", "昌江区高新区", 43.0, "本年原始（截止日最近两日）"),
                ("2026-08-23", "珠山区新厂街道", 44.0, "本年原始（截止日最近两日）"),
            ],
        )

    # R06-4：分段识别函数按通配规则区分审核/原始段，并覆盖年初只有原始段的情况。
    def test_detect_noise_segment_kind_and_early_year_single_segment(self) -> None:
        self.assertEqual(
            weekly_charts.NOISE_SEGMENT_FILE_PATTERNS,
            (
                ("审核", "噪声日均值_审核_本年截至末两日前_*.xlsx"),
                ("原始", "噪声日均值_原始_本年末两日_*.xlsx"),
            ),
        )
        self.assertEqual(
            weekly_charts.detect_noise_segment_kind(
                Path("原始数据") / "噪声日均值_审核_本年截至末两日前_2026-01-01至2026-08-21.xlsx"),
            "审核",
        )
        self.assertEqual(
            weekly_charts.detect_noise_segment_kind(
                Path("原始数据") / "噪声日均值_原始_本年末两日_2026-08-22至2026-08-23.xlsx"),
            "原始",
        )
        self.assertIsNone(
            weekly_charts.detect_noise_segment_kind(Path("四国控站日均原始_2026-08-17_2026-08-23.xls")))

        early_segments = list(weekly_charts.build_weekly_noise_report_segments(date(2028, 1, 2)))
        self.assertEqual(
            [filename for _, filename, _, _ in early_segments],
            ["噪声日均值_原始_本年末两日_2028-01-01至2028-01-02.xlsx"],
        )
        self.assertEqual(weekly_charts.detect_noise_segment_kind(Path(early_segments[0][1])), "原始")

    # R06-5：在线缺段时触发补下载，按分段识别解析并合并审核/原始记录。
    def test_prepare_weekly_noise_downloads_and_merges_when_missing(self) -> None:
        reviewed_name = "噪声日均值_审核_本年截至末两日前_2026-01-01至2026-08-21.xlsx"
        raw_name = "噪声日均值_原始_本年末两日_2026-08-22至2026-08-23.xlsx"
        downloaded = [Path("下载归档") / reviewed_name, Path("下载归档") / raw_name, Path("下载归档") / "说明.txt"]
        archive_dir = Path("下载归档目录")
        parsed_sources: list[tuple[str, str]] = []

        def fake_parse(path: Path, source: str):
            parsed_sources.append((path.name, source))
            if path.name == reviewed_name:
                return [{"站点": "昌江区高新区", "时间": "2026-08-22", "Ln(dB)": 61.0}]
            return [
                {"站点": "昌江区高新区", "时间": "2026-08-22", "Ln(dB)": 43.0},
                {"站点": "景兴大道", "时间": "2026-08-23", "Ln(dB)": 44.0},
            ]

        with TemporaryDirectory() as folder:
            run_dir = Path(folder) / "run"
            run_dir.mkdir()
            with (
                patch.object(weekly_charts, "_reuse_weekly_noise", return_value=([], [reviewed_name, raw_name])),
                patch.object(
                    weekly_charts, "run_noise_download", return_value=(downloaded, archive_dir)) as download,
                patch.object(weekly_charts, "parse_noise_query_rows", side_effect=fake_parse),
            ):
                result = weekly_charts._prepare_weekly_noise(self.cutoff, run_dir)
            download.assert_called_once_with(self.cutoff, run_dir)
            self.assertEqual(
                parsed_sources,
                [(reviewed_name, "本年审核（截止日前两日以前）"), (raw_name, "本年原始（截止日最近两日）")],
            )
            self.assertIsInstance(result, weekly_charts._NoiseResult)
            self.assertEqual(result.source_archive, archive_dir)
            self.assertEqual(
                [(row["时间"], row["站点"], row["Ln(dB)"]) for row in result.records],
                [("2026-08-22", "昌江区高新区", 43.0), ("2026-08-23", "景兴大道", 44.0)],
            )

            reused_records = [{"站点": "景兴大道", "时间": "2026-08-23", "Ln(dB)": 44.0}]
            with (
                patch.object(weekly_charts, "_reuse_weekly_noise", return_value=(reused_records, [])),
                patch.object(weekly_charts, "run_noise_download", side_effect=AssertionError("不得下载")),
            ):
                reused_result = weekly_charts._prepare_weekly_noise(self.cutoff, run_dir)
            self.assertEqual(reused_result.records, reused_records)
            self.assertEqual(reused_result.source_archive, run_dir / "原始数据")

    # R06-6：离线缺段直接报错并列出文件名，不触发下载；两段齐时返回本期原始数据目录。
    def test_load_weekly_noise_raises_without_download_when_missing(self) -> None:
        raw_name = "噪声日均值_原始_本年末两日_2026-08-22至2026-08-23.xlsx"
        with TemporaryDirectory() as folder:
            run_dir = Path(folder) / "run"
            run_dir.mkdir()
            with (
                patch.object(weekly_charts, "_reuse_weekly_noise", return_value=([], [raw_name])),
                patch.object(
                    weekly_charts, "run_noise_download", side_effect=AssertionError("离线不得下载")) as download,
            ):
                with self.assertRaises(WeeklyChartError) as raised:
                    weekly_charts._load_weekly_noise(self.cutoff, run_dir)
            download.assert_not_called()
            self.assertIn(raw_name, str(raised.exception))
            self.assertIn("手动补数说明.txt", str(raised.exception))

            reused_records = [{"站点": "昌江区高新区", "时间": "2026-08-23", "Ln(dB)": 43.0}]
            with (
                patch.object(weekly_charts, "_reuse_weekly_noise", return_value=(reused_records, [])),
                patch.object(weekly_charts, "run_noise_download", side_effect=AssertionError("离线不得下载")),
            ):
                result = weekly_charts._load_weekly_noise(self.cutoff, run_dir)
            self.assertIsInstance(result, weekly_charts._NoiseResult)
            self.assertEqual(result.records, reused_records)
            self.assertEqual(result.source_archive, run_dir / "原始数据")


class R07CleanupTests(unittest.TestCase):
    report_date = date(2026, 8, 24)

    # 定位固定周的真实原始材料样本目录。
    def _sample_raw_dir(self) -> Path:
        return (
            Path(__file__).resolve().parents[1]
            / "每周图表归档"
            / "2026-08-24"
            / "20260824_080039"
            / "原始数据"
        )

    # R07-1：正式仅下载跳过统计组装与台账清单，只写唯一完成标记。
    def test_r07_1_download_only_skips_assembly_and_writes_single_completion_marker(self) -> None:
        materials = WeeklyMaterials(*[object() for _ in range(6)])
        with TemporaryDirectory() as folder:
            output_root = Path(folder) / "archive"
            with (
                patch.object(weekly_charts, "prepare_weekly_materials", return_value=materials),
                patch.object(weekly_charts, "_assemble_weekly_payload") as assemble,
                patch.object(weekly_charts, "save_weekly_payload") as save_payload,
                patch.object(weekly_charts, "write_weekly_checklist") as write_checklist,
                patch.object(
                    weekly_charts, "check_and_write_weekly_material_status", return_value=True
                ) as check,
                patch.object(weekly_charts, "generate_weekly_outputs") as generate,
                patch.object(weekly_charts, "open_output_directory") as opener,
            ):
                result = weekly_main(
                    [
                        "--report-date", self.report_date.isoformat(),
                        "--output-root", str(output_root), "--download-only", "--quiet",
                    ]
                )
            run_dir = next((output_root / self.report_date.isoformat()).iterdir())
            self.assertEqual(result, 0)
            check.assert_called_once_with(self.report_date, run_dir)
            for mocked in (assemble, save_payload, write_checklist, generate, opener):
                mocked.assert_not_called()
            self.assertTrue((run_dir / "数据准备完成.txt").is_file())
            for absent in (
                "仅下载完成.txt", "数据准备失败.txt", "生成失败.txt",
                "每周图表数据台账.json", "下载与图表复核清单.txt",
            ):
                self.assertFalse((run_dir / absent).exists())

    # R07-2：仅下载失败只写唯一的 生成失败.txt，并附带“本次成功文件已保留”提示。
    def test_r07_2_download_only_failure_writes_single_failure_file(self) -> None:
        for failure_kind in ("prepare", "check"):
            with self.subTest(failure_kind=failure_kind), TemporaryDirectory() as folder:
                output_root = Path(folder) / "archive"
                materials = WeeklyMaterials(*[object() for _ in range(6)])
                if failure_kind == "prepare":
                    prepare_patch = patch.object(
                        weekly_charts, "prepare_weekly_materials",
                        side_effect=WeeklyChartError("取材失败"),
                    )
                    expected_text = "取材失败"
                    check_result = True
                else:
                    prepare_patch = patch.object(
                        weekly_charts, "prepare_weekly_materials", return_value=materials
                    )
                    expected_text = "材料检查未通过"
                    check_result = False
                with (
                    prepare_patch as prepare,
                    patch.object(weekly_charts, "load_weekly_materials") as load,
                    patch.object(
                        weekly_charts, "check_and_write_weekly_material_status",
                        return_value=check_result,
                    ) as check,
                    patch.object(weekly_charts, "_assemble_weekly_payload") as assemble,
                    patch.object(weekly_charts, "generate_weekly_outputs") as generate,
                    patch.object(weekly_charts, "open_output_directory") as opener,
                ):
                    result = weekly_main(
                        [
                            "--report-date", self.report_date.isoformat(),
                            "--output-root", str(output_root), "--download-only", "--quiet",
                        ]
                    )
                run_dir = next((output_root / self.report_date.isoformat()).iterdir())
                self.assertEqual(result, 3)
                prepare.assert_called_once()
                load.assert_not_called()
                check.assert_called_once_with(self.report_date, run_dir)
                assemble.assert_not_called()
                generate.assert_not_called()
                opener.assert_not_called()
                failure_text = (run_dir / "生成失败.txt").read_text(encoding="utf-8")
                self.assertIn(expected_text, failure_text)
                self.assertIn("本次成功文件已保留，下次只补缺失项。", failure_text)
                self.assertEqual(
                    sorted(path.name for path in run_dir.iterdir() if path.name.endswith("失败.txt")),
                    ["生成失败.txt"],
                )
                self.assertFalse((run_dir / "数据准备完成.txt").exists())

    # R07-3：噪声下载成功不留日志文件，失败才写 噪声下载日志.txt 并报错。
    def test_r07_3_noise_download_log_written_only_on_failure(self) -> None:
        cutoff = date(2026, 8, 23)
        raw_name = "噪声日均值_原始_本年末两日_2026-08-22至2026-08-23.xlsx"
        with TemporaryDirectory() as folder:
            run_dir = Path(folder) / "run"
            raw_dir = run_dir / "原始数据"
            raw_dir.mkdir(parents=True)
            archive = Path(folder) / "archive"
            archive.mkdir()
            (archive / raw_name).write_text("占位文件", encoding="utf-8")
            success_runs = [
                SimpleNamespace(returncode=0, stdout="", stderr=""),
                SimpleNamespace(returncode=0, stdout=f"ARCHIVE={archive}\n", stderr=""),
            ]
            with patch.object(weekly_charts.subprocess, "run", side_effect=success_runs):
                destinations, returned_archive = weekly_charts.run_noise_download(cutoff, run_dir)
            self.assertEqual(destinations, [raw_dir / raw_name])
            self.assertEqual(returned_archive, archive)
            self.assertFalse((run_dir / "噪声下载日志.txt").exists())

        with TemporaryDirectory() as folder:
            run_dir = Path(folder) / "run"
            run_dir.mkdir()
            failed_runs = [
                SimpleNamespace(returncode=0, stdout="", stderr=""),
                SimpleNamespace(returncode=1, stdout="下载输出", stderr="下载错误"),
            ]
            with patch.object(weekly_charts.subprocess, "run", side_effect=failed_runs):
                with self.assertRaisesRegex(WeeklyChartError, "噪声下载日志.txt"):
                    weekly_charts.run_noise_download(cutoff, run_dir)
            log_text = (run_dir / "噪声下载日志.txt").read_text(encoding="utf-8")
            self.assertIn("下载输出", log_text)
            self.assertIn("下载错误", log_text)

    # R07-4：材料检查只在屏幕打印，不再写 每周七图数据准备情况.txt。
    def test_r07_4_material_status_prints_without_writing_file(self) -> None:
        report_date = date(2026, 8, 9)
        with TemporaryDirectory() as folder:
            run_dir = Path(folder) / "run"
            (run_dir / "原始数据").mkdir(parents=True)
            output = io.StringIO()
            with (
                patch.object(
                    weekly_charts, "check_weekly_materials",
                    return_value=[
                        ("城市日均原始", True, run_dir / "a.xls"),
                        ("区县累计同比", False, run_dir / "b.xls"),
                    ],
                ),
                patch.object(weekly_charts, "QUIET_OUTPUT", False),
                redirect_stdout(output),
            ):
                complete = check_and_write_weekly_material_status(report_date, run_dir)
            self.assertFalse(complete)
            printed = output.getvalue()
            self.assertIn("[√] 城市日均原始", printed)
            self.assertIn("[×] 区县累计同比", printed)
            self.assertIn("本次成功文件已保留，下次只补缺失项。", printed)
            self.assertFalse((run_dir / "每周七图数据准备情况.txt").exists())

    # R07-5：离线出图主路正常写出台账与清单，并清掉残留的 生成失败.txt。
    def test_r07_5_offline_generation_writes_payload_and_clears_failure_marker(self) -> None:
        with TemporaryDirectory() as folder:
            archive = Path(folder) / "archive"
            shutil.copytree(self._sample_raw_dir(), archive / "原始数据")
            (archive / "生成失败.txt").write_text("旧失败", encoding="utf-8")
            with (
                patch.object(weekly_charts, "generate_weekly_outputs") as generate,
                patch.object(weekly_charts, "open_output_directory") as opener,
            ):
                result = weekly_main(
                    [
                        "--report-date", self.report_date.isoformat(),
                        "--existing-run-dir", str(archive), "--quiet",
                    ]
                )
            self.assertEqual(result, 0)
            generate.assert_called_once_with(
                archive.resolve(), archive.resolve() / "每周图表数据台账.json"
            )
            opener.assert_called_once_with(archive.resolve())
            self.assertTrue((archive / "每周图表数据台账.json").is_file())
            self.assertTrue((archive / "下载与图表复核清单.txt").is_file())
            self.assertFalse((archive / "生成失败.txt").exists())
            self.assertFalse((archive / "仅下载完成.txt").exists())
            self.assertFalse((archive / "数据准备失败.txt").exists())


if __name__ == "__main__":
    unittest.main()
