"""Compatibility entry points for official report cache operations.

The implementation lives in data_sources.air_quality.official_report_cache.
Existing callers keep importing this module while the migration happens in batches.
"""

from data_sources.air_quality.official_report_cache import (
    OFFICIAL_XLS_SIGNATURE,
    OfficialReportCacheError,
    _cached_entry,
    _historical_candidates,
    _new_index,
    _validate_official_file,
    acquire_official_report,
    file_sha256,
    get_cached_official_report,
    is_official_xls,
    load_report_cache_index,
    register_official_report,
    report_request_key,
    save_report_cache_index,
)
