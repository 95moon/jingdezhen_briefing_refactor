"""V2-03 验收：存储层统一出口可导入且与原模块符号同一对象。"""

import unittest

import city_daily_ledger
import county_daily_ledger
import daily_official_validators
import official_report_cache
import station_daily_ledger
import station_hourly_ledger
from jingdezhen_air.storage import city_ledger, report_cache, station_ledger


class V2StorageTest(unittest.TestCase):
    def test_city_ledger_reexports_city_and_county_symbols(self):
        expected = {
            "POLLUTANT_KEYS": city_daily_ledger.POLLUTANT_KEYS,
            "CityDailyLedgerError": city_daily_ledger.CityDailyLedgerError,
            "CityDailySyncResult": city_daily_ledger.CityDailySyncResult,
            "load_ledger": city_daily_ledger.load_ledger,
            "materialize_city_daily": city_daily_ledger.materialize_city_daily,
            "export_excel_view": city_daily_ledger.export_excel_view,
            "load_county_ledger": county_daily_ledger.load_county_ledger,
            "update_county_ledger": county_daily_ledger.update_county_ledger,
        }
        for name, original in expected.items():
            self.assertIs(getattr(city_ledger, name), original, name)
            self.assertIn(name, city_ledger.__all__)

    def test_station_ledger_reexports_daily_and_hourly_symbols(self):
        expected = {
            "StationDailyLedgerError": station_daily_ledger.StationDailyLedgerError,
            "load_station_daily_ledger": station_daily_ledger.load_station_daily_ledger,
            "materialize_station_daily": station_daily_ledger.materialize_station_daily,
            "export_station_daily_workbook": station_daily_ledger.export_station_daily_workbook,
            "POLLUTANTS": station_hourly_ledger.POLLUTANTS,
            "MANUAL_ACTIONS": station_hourly_ledger.MANUAL_ACTIONS,
            "StationHourlyLedgerError": station_hourly_ledger.StationHourlyLedgerError,
            "get_hourly_payload_offline": station_hourly_ledger.get_hourly_payload_offline,
            "import_four_station_official_export": station_hourly_ledger.import_four_station_official_export,
        }
        for name, original in expected.items():
            self.assertIs(getattr(station_ledger, name), original, name)
            self.assertIn(name, station_ledger.__all__)

    def test_report_cache_reexports_cache_and_validator_symbols(self):
        expected = {
            "OFFICIAL_XLS_SIGNATURE": official_report_cache.OFFICIAL_XLS_SIGNATURE,
            "OfficialReportCacheError": official_report_cache.OfficialReportCacheError,
            "is_official_xls": official_report_cache.is_official_xls,
            "acquire_official_report": official_report_cache.acquire_official_report,
            "DailyOfficialValidationError": daily_official_validators.DailyOfficialValidationError,
            "validate_province_hourly_qc_export": daily_official_validators.validate_province_hourly_qc_export,
            "validate_dust_reference_export": daily_official_validators.validate_dust_reference_export,
        }
        for name, original in expected.items():
            self.assertIs(getattr(report_cache, name), original, name)
            self.assertIn(name, report_cache.__all__)


if __name__ == "__main__":
    unittest.main()
