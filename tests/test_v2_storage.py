"""V2-03 验收：存储层统一出口重新导出各实现模块符号。

检查从台账和缓存入口导入的函数是否指向对应实现。
"""

# 标准库
import unittest

# 项目内部模块
from jingdezhen_air.storage import (
    city_daily,
    city_ledger,
    county_daily,
    official_cache,
    official_validators,
    report_cache,
    station_daily,
    station_hourly,
    station_ledger,
)


class V2StorageTest(unittest.TestCase):
    def test_city_ledger_reexports_city_and_county_symbols(self):
        expected = {
            "POLLUTANT_KEYS": city_daily.POLLUTANT_KEYS,
            "CityDailyLedgerError": city_daily.CityDailyLedgerError,
            "CityDailySyncResult": city_daily.CityDailySyncResult,
            "load_ledger": city_daily.load_ledger,
            "materialize_city_daily": city_daily.materialize_city_daily,
            "export_excel_view": city_daily.export_excel_view,
            "load_county_ledger": county_daily.load_county_ledger,
            "update_county_ledger": county_daily.update_county_ledger,
        }
        for name, original in expected.items():
            self.assertIs(getattr(city_ledger, name), original, name)
            self.assertIn(name, city_ledger.__all__)

    def test_station_ledger_reexports_daily_and_hourly_symbols(self):
        expected = {
            "StationDailyLedgerError": station_daily.StationDailyLedgerError,
            "load_station_daily_ledger": station_daily.load_station_daily_ledger,
            "materialize_station_daily": station_daily.materialize_station_daily,
            "export_station_daily_workbook": station_daily.export_station_daily_workbook,
            "POLLUTANTS": station_hourly.POLLUTANTS,
            "MANUAL_ACTIONS": station_hourly.MANUAL_ACTIONS,
            "StationHourlyLedgerError": station_hourly.StationHourlyLedgerError,
            "get_hourly_payload_offline": station_hourly.get_hourly_payload_offline,
            "import_four_station_official_export": station_hourly.import_four_station_official_export,
        }
        for name, original in expected.items():
            self.assertIs(getattr(station_ledger, name), original, name)
            self.assertIn(name, station_ledger.__all__)

    def test_report_cache_reexports_cache_and_validator_symbols(self):
        expected = {
            "OFFICIAL_XLS_SIGNATURE": official_cache.OFFICIAL_XLS_SIGNATURE,
            "OfficialReportCacheError": official_cache.OfficialReportCacheError,
            "is_official_xls": official_cache.is_official_xls,
            "acquire_official_report": official_cache.acquire_official_report,
            "DailyOfficialValidationError": official_validators.DailyOfficialValidationError,
            "validate_province_hourly_qc_export": official_validators.validate_province_hourly_qc_export,
            "validate_dust_reference_export": official_validators.validate_dust_reference_export,
        }
        for name, original in expected.items():
            self.assertIs(getattr(report_cache, name), original, name)
            self.assertIn(name, report_cache.__all__)


if __name__ == "__main__":
    unittest.main()
