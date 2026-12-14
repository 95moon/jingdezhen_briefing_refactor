"""Compatibility entry points for local-only daily-chart material loading.

The implementation lives in data_sources.air_quality.daily_ledger_materials.
Existing callers keep importing this module while the migration happens in batches.
"""

from data_sources.air_quality.daily_ledger_materials import (
    DUST_NS_TYPE,
    DUST_REPORT_PATH,
    DailyLedgerOnlyError,
    city_ledger_workbook_path,
    dust_reference_query,
    load_ledger_only_materials,
)
