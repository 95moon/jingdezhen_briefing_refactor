import tempfile
import unittest
from datetime import date
from pathlib import Path
from business.air_quality.daily_payload import DailyPayloadDependencies, build_payload_from_prepared_daily_data
class DailyPayloadModuleTests(unittest.TestCase):
    def test_payload_builder_uses_injected_rules_and_keeps_output_sections(self) -> None:
        calls=[]
        def corrections(daily, *, target_date): calls.append("corrections"); return []
        def excel_overrides(daily, *, overrides_path, target_date): calls.append("excel_overrides"); return []
        def assess(daily, *, target_date): calls.append("assess"); return {"status":"passed","alert_count":0,"alerts":[],"checks":[]}
        def no_write(*args): calls.append("write")
        def parse_dust(path): calls.append("dust"); return []
        def accumulation(*args, **kwargs): calls.append("accumulation"); return [{"city":"景德镇市"}]
        def difference(*args, **kwargs): calls.append("difference"); return {"difference":0}
        def daily_rows(*args, **kwargs): calls.append("daily_rows"); return [{"city":"景德镇市","aqi":40}]
        with tempfile.TemporaryDirectory() as folder:
            root=Path(folder)
            deps=DailyPayloadDependencies(apply_city_daily_quality_corrections=corrections,apply_excel_manual_overrides=excel_overrides,assess_city_daily_quality=assess,write_station_hourly_daily_quality_control=no_write,write_city_daily_quality_control=no_write,parse_dust_accumulation=parse_dust,build_accumulation_rows_from_daily=accumulation,build_jingdezhen_ganzhou_pm25_difference=difference,build_daily_rows=daily_rows,daily_qc_corrections_path=root/"corrections.json",city_daily_manual_overrides_path=root/"overrides.json",daily_chart_error=RuntimeError,city_daily_ledger_error=ValueError,previous_month_raw_through_day=9,generated_at=lambda:"2026-11-01T00:00:00+08:00")
            payload=build_payload_from_prepared_daily_data(target_date=date(2026,8,27),run_dir=root/"run",decision_date=date(2026,8,28),reviewed_end=date(2026,7,31),raw_start=date(2026,8,1),daily={"景德镇市":{date(2026,8,27):{"aqi":40}}},hourly={"rows":[]},prior_year_dust_path=root/"prior-year.xls",prior_month_dust_path=root/"prior-month.xls",station_hourly_quality_control={"status":"passed","blocks_output":False},excel_manual_import={"status":"not_found"},source_files={"raw":"raw.xls"},local_data_reuse={"prior_year_dust":{"offline":True}},data_mode="test",reviewed_start=date(2026,1,1),dependencies=deps)
        self.assertEqual(payload["data_mode"],"test"); self.assertEqual(payload["daily"]["rows"][0]["aqi"],40); self.assertEqual(payload["year"]["rows"],[{"city":"景德镇市"}]); self.assertEqual(payload["current_year_daily_periods"]["raw_start"],"2026-08-01"); self.assertEqual(payload["generated_at"],"2026-11-01T00:00:00+08:00"); self.assertIn("corrections",calls); self.assertEqual(calls.count("accumulation"),2)
if __name__ == "__main__": unittest.main()
