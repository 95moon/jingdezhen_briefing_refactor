"""Compatibility entry points for the city daily ledger.

The actual responsibilities now live in two focused modules:
- business.air_quality.city_daily_ledger_rules: in-memory business rules;
- data_sources.air_quality.city_daily_ledger_storage: JSON and Excel/Node.js I/O.

Existing callers continue importing this module so the migration can happen in batches.
"""

from business.air_quality.city_daily_ledger_rules import (
    POLLUTANT_KEYS,
    CityDailyLedgerError,
    _next_month_review_due,
    _normalized_values,
    has_completed_monthly_review,
    materialize,
    merge_source,
    missing_dates,
    monthly_review_refresh_required,
    new_ledger,
    record_completed_monthly_review,
    record_pending_monthly_review,
)
from data_sources.air_quality.city_daily_ledger_storage import (
    apply_excel_manual_overrides,
    apply_manual_corrections,
    export_excel_view,
    import_excel_manual_overrides,
    load_ledger,
    save_ledger,
)
