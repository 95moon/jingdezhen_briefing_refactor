import sys
import types
import unittest
from datetime import date

_fake_xlrd = types.ModuleType("xlrd")
_fake_xlrd.open_workbook = lambda *args, **kwargs: None
sys.modules.setdefault("xlrd", _fake_xlrd)

import daily_official_validators as validators_facade
import station_hourly_ledger as station_facade
from data_sources.air_quality import daily_official_validators as validators_impl
from data_sources.air_quality import station_hourly_ledger as station_impl


class AirQualityInputFacadeTests(unittest.TestCase):
    def test_validator_facade_exports_implementation(self) -> None:
        self.assertIs(
            validators_facade.DailyOfficialValidationError,
            validators_impl.DailyOfficialValidationError,
        )
        self.assertIs(
            validators_facade.validate_dust_reference_export,
            validators_impl.validate_dust_reference_export,
        )
        self.assertIs(
            validators_facade.validate_province_hourly_qc_export,
            validators_impl.validate_province_hourly_qc_export,
        )

    def test_station_facade_exports_implementation(self) -> None:
        for name in (
            "POLLUTANTS",
            "MANUAL_ACTIONS",
            "StationHourlyLedgerError",
            "load_hourly_ledger",
            "save_hourly_ledger",
            "parse_four_station_official_export",
            "merge_hourly_records",
            "expected_window_hours",
            "hourly_window_status",
            "get_hourly_payload_offline",
            "acquire_four_station_hourly_window",
        ):
            self.assertIs(getattr(station_facade, name), getattr(station_impl, name))

    def test_original_hour_window_contract_is_preserved(self) -> None:
        self.assertEqual(
            len(
                station_facade.expected_window_hours(
                    date(2026, 8, 1), date(2026, 8, 2)
                )
            ),
            31,
        )
        self.assertEqual(
            station_facade.POLLUTANTS,
            ("PM2.5", "PM10", "SO2", "NO2", "CO", "O3"),
        )


if __name__ == "__main__":
    unittest.main()
