"""Compatibility entry points for official report validators.

The implementation lives in data_sources.air_quality.daily_official_validators.
"""

from data_sources.air_quality.daily_official_validators import (
    DailyOfficialValidationError,
    validate_dust_reference_export,
    validate_province_hourly_qc_export,
)
