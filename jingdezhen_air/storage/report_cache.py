# 导读：官方导出表校验（official_validators）与官方报表缓存（official_cache）的统一导出入口，集中转出两模块公开符号。
"""官方报表缓存与每日官方表校验统一出口：重新导出 official_validators 与 official_cache 的公开符号。

官方报表从哪里取得由 official_cache.py 决定，报表内容是否符合本次查询要求由 official_validators.py 检查。
"""

# 官方导出表校验（official_validators）：全省小时质控表与剔沙审核累计表的格式、范围完整性核对
from .official_validators import (
    DailyOfficialValidationError,
    find_official_column,
    find_official_header,
    validate_dust_reference_export,
    validate_province_hourly_qc_export,
)
# 官方报表缓存（official_cache）：人工目录→长期缓存→历史归档→在线下载的本地优先复用与索引登记
from .official_cache import (
    OFFICIAL_XLS_SIGNATURE,
    OfficialReportCacheError,
    acquire_official_report,
    file_sha256,
    get_cached_official_report,
    is_official_xls,
    load_report_cache_index,
    register_official_report,
    report_request_key,
    save_report_cache_index,
)

# 对外公开名称清单：与上面导入的符号一一对应，供 from jingdezhen_air.storage.report_cache import * 使用
__all__ = [
    "OFFICIAL_XLS_SIGNATURE",
    "OfficialReportCacheError",
    "is_official_xls",
    "file_sha256",
    "load_report_cache_index",
    "save_report_cache_index",
    "report_request_key",
    "register_official_report",
    "get_cached_official_report",
    "acquire_official_report",
    "DailyOfficialValidationError",
    "find_official_header",
    "find_official_column",
    "validate_province_hourly_qc_export",
    "validate_dust_reference_export",
]
