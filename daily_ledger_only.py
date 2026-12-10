"""Strict local-only material loading for daily five-chart regeneration.

============================================================================
模块定位与职责（教学导读）
============================================================================

本模块支持"完全离线"重新生成每日五图：不访问平台，只从本地长期台账、Excel 人工
有效值、同比报表缓存中加载全部材料。缺失任何材料都收集起来一次性报错，绝不回退在线。

它对应 generate_daily_charts.py 里 build_ledger_only_payload() 调用的 load_ledger_only_materials()。

【核心函数】
  load_ledger_only_materials()  加载全部离线材料，缺什么记什么，最后统一抛错
  dust_reference_query()        构造剔沙参考报表的查询参数
  city_ledger_workbook_path()   拼接城市台账 Excel 的路径
============================================================================
"""

from __future__ import annotations

from datetime import date, timedelta
from pathlib import Path
from typing import Callable, Iterable, Sequence

from city_daily_ledger import (
    CityDailyLedgerError,
    import_excel_manual_overrides,
    load_ledger,
    materialize,
)
from daily_official_validators import validate_dust_reference_export
from official_report_cache import OfficialReportCacheError, get_cached_official_report
from station_hourly_ledger import (
    StationHourlyLedgerError,
    get_hourly_payload_offline,
    import_excel_manual_quality_actions,
    station_hourly_workbook_path,
)


DUST_REPORT_PATH = "/Page/CityPollutantAnChangeNSD_Copy_2"  # 平台内剔沙报表页面路径
DUST_NS_TYPE = "2"                                          # 剔沙报表的类型标识


# [BEGINNER-GUIDE] 类 DailyLedgerOnlyError
# 作用：离线出图的专用异常，继承 RuntimeError。它一次性携带"所有缺失材料的问题清单"，
#       让调用方（generate_daily_charts.py）能把完整原因转成用户可见提示。
class DailyLedgerOnlyError(RuntimeError):
    """Raised with the complete local-material problem list; never falls online."""

    # 内部工具 __init__()：把问题列表逐条拼成多行信息，作为异常消息传给父类 RuntimeError。
    def __init__(self, problems: Sequence[str]):
        self.problems = list(problems)
        detail = "\n".join(f"- {item}" for item in self.problems)
        super().__init__(f"离线重生成缺少或无法读取必要本地材料：\n{detail}")


# [BEGINNER-GUIDE] 函数 city_ledger_workbook_path()
# 作用：按项目根目录和年份拼接"城市日值台账 Excel"的路径。
# 谁调用：load_ledger_only_materials（定位城市台账 Excel）。
# 返回结果：Excel 路径（Path）。
def city_ledger_workbook_path(project_dir: Path, year: int) -> Path:
    return (
        project_dir
        / "空气质量数据台账"
        / str(year)
        / f"所有地市日数据更新台账_{year}.xlsx"
    )


# [BEGINNER-GUIDE] 函数 dust_reference_query()
# 作用：构造"剔沙参考报表"的查询参数字典（报告类型、起止日期、审核口径、页面路径），
#       供报表缓存模块 get_cached_official_report 用同样的参数去匹配缓存。
# 谁调用：build_live_payload（在线）/ load_ledger_only_materials（离线）。
# 返回结果：查询参数字典。
def dust_reference_query(
    *, report_type: str,    # 报告类型（如 prior_year_dust / prior_month_dust）。
    start_date: date,       # 查询起始日。
    end_date: date,         # 查询截止日。
) -> dict[str, object]:
    return {
        "report_type": report_type,
        "start_date": start_date.isoformat(),
        "end_date": end_date.isoformat(),
        "verity_state": "1",           # 审核口径
        "ns_type": DUST_NS_TYPE,
        "report_path": DUST_REPORT_PATH,
    }


# [BEGINNER-GUIDE] 函数 load_ledger_only_materials()
# 作用：加载"完全离线出图"所需的全部本地材料：城市台账→物化 daily、Excel 人工值、
#       两份剔沙同比报表（从缓存）、四站小时数据。任何一项缺失/失败都记入 problems，
#       最后统一抛 DailyLedgerOnlyError（绝不静默回退在线）。
# 谁调用：generate_daily_charts.py 的 build_ledger_only_payload（--ledger-only 分支）。
# 返回结果：材料字典（daily/hourly/prior_year_dust_path/prior_month_dust_path/
#           city_ledger_workbook/station_hourly_manual_workbook/excel_manual_import/offline_audit）。
def load_ledger_only_materials(
    *,
    target_date: date,                              # 统计日。
    year_start: date,                               # 年初（物化 daily 的起始日）。
    raw_start: date,                                # 原始段起始日（物化口径）。
    prior_year_start: date,                         # 上年同期报表起始日。
    prior_month_start: date,                        # 上年同月报表起始日。
    prior_target_date: date,                        # 上年对应统计日。
    project_dir: Path,                              # 项目根目录。
    city_ledger_path: Path,                         # 城市日值台账 JSON 路径。
    corrections_path: Path,                         # 质控修正 JSON 路径。
    overrides_path: Path,                           # 人工值输出 JSON 路径。
    report_cache_index_path: Path,                  # 报表缓存索引路径。
    hourly_ledger_path: Path,                       # 四站小时台账 JSON 路径。
    cities: Iterable[str],                          # 城市集合。
    stations: Sequence[str],                        # 四站名单。
    dust_structure_parser: Callable[[Path], Sequence[object]],  # 剔沙报表结构解析器。
    city_workbook_path: Path | None = None,                  # 城市台账 Excel（缺省按年拼）。
    station_hourly_manual_workbook_path: Path | None = None,  # 四站小时人工 Excel（缺省按年拼）。
) -> dict[str, object]:
    """Load every required local input and report all failures together."""
    problems: list[str] = []   # 收集所有缺失/失败项，最后统一抛错
    # 步骤1：确定城市台账 Excel 路径（显式传入或用默认拼法）。
    workbook_path = city_workbook_path or city_ledger_workbook_path(
        project_dir, target_date.year
    )
    excel_import: dict[str, object] | None = None
    daily = None
    prior_year_path = None
    prior_month_path = None
    hourly = None
    offline_audit: dict[str, object] = {}

    # 步骤2：读城市日值台账；文件缺失或读失败都记入 problems。
    ledger = None
    if not city_ledger_path.is_file():
        problems.append(f"缺少城市日值长期台账：{city_ledger_path}")
    else:
        try:
            ledger = load_ledger(city_ledger_path)
        except (OSError, ValueError, CityDailyLedgerError) as exc:
            problems.append(f"城市日值长期台账无法读取：{exc}")

    # 步骤3：读城市台账 Excel 人工有效值（台账正常时才导入）。
    if not workbook_path.is_file():
        problems.append(f"缺少城市日值Excel人工有效值台账：{workbook_path}")
    elif ledger is not None:
        try:
            excel_import = import_excel_manual_overrides(
                project_dir=project_dir,
                ledger_path=city_ledger_path,
                corrections_path=corrections_path,
                overrides_path=overrides_path,
                year=target_date.year,
                workbook_path=workbook_path,
            )
        except (OSError, ValueError, CityDailyLedgerError) as exc:
            problems.append(f"城市日值Excel人工有效值无法读取：{exc}")

    # 步骤4：把台账物化成 daily（按审核/原始口径），失败记入 problems。
    if ledger is not None:
        try:
            daily = materialize(
                ledger,
                cities=cities,
                start_date=year_start,
                end_date=target_date,
                raw_start=raw_start,
            )
        except (OSError, ValueError, CityDailyLedgerError) as exc:
            problems.append(f"城市日值长期台账effective data不完整：{exc}")

    # 步骤5：从缓存加载两份剔沙同比报表（上年同期、上年同月），失败记入 problems。
    reference_specs = (
        (
            "prior_year_dust",
            prior_year_start,
            "上年同期剔沙审核累计报表",
        ),
        (
            "prior_month_dust",
            prior_month_start,
            "上年同月剔沙审核累计报表",
        ),
    )
    reference_results: dict[str, Path] = {}
    for report_type, start, label in reference_specs:
        query = dust_reference_query(
            report_type=report_type,
            start_date=start,
            end_date=prior_target_date,
        )
        try:
            cached_path, audit = get_cached_official_report(
                index_path=report_cache_index_path,
                category="dust_reference",
                query=query,
                validator=lambda path, requested_start=start: validate_dust_reference_export(
                    path,
                    start_date=requested_start,
                    end_date=prior_target_date,
                    structure_parser=dust_structure_parser,
                ),
            )
            reference_results[report_type] = cached_path
            offline_audit[report_type] = audit
        except (OSError, ValueError, OfficialReportCacheError) as exc:
            problems.append(
                f"缺少 {start.isoformat()} 至 {prior_target_date.isoformat()} "
                f"{label}：{exc}"
            )

    # 步骤6：读四站小时人工 Excel 和四站小时长期数据，失败记入 problems。
    hourly_workbook_path = (
        station_hourly_manual_workbook_path
        or station_hourly_workbook_path(project_dir, target_date.year)
    )
    try:
        hourly_excel_import = import_excel_manual_quality_actions(
            project_dir=project_dir,
            ledger_path=hourly_ledger_path,
            year=target_date.year,
            workbook_path=hourly_workbook_path,
        )
        offline_audit["four_station_hourly_manual_excel"] = hourly_excel_import
    except (OSError, ValueError, StationHourlyLedgerError) as exc:
        problems.append(f"景德镇四国控站小时人工Excel无法读取：{exc}")

    try:
        hourly, hourly_audit = get_hourly_payload_offline(
            ledger_path=hourly_ledger_path,
            stations=stations,
            start_date=target_date,
            end_date=target_date + timedelta(days=1),
        )
        offline_audit["four_station_hourly"] = hourly_audit
    except (OSError, ValueError, StationHourlyLedgerError) as exc:
        problems.append(f"景德镇四国控站小时长期数据不可用：{exc}")

    # 步骤7：有任何问题就一次性抛错；否则取出两份剔沙路径并返回全部材料。
    if problems:
        raise DailyLedgerOnlyError(problems)
    prior_year_path = reference_results["prior_year_dust"]
    prior_month_path = reference_results["prior_month_dust"]
    return {
        "daily": daily,
        "hourly": hourly,
        "prior_year_dust_path": prior_year_path,
        "prior_month_dust_path": prior_month_path,
        "city_ledger_workbook": workbook_path.resolve(),
        "station_hourly_manual_workbook": hourly_workbook_path.resolve(),
        "excel_manual_import": excel_import,
        "offline_audit": offline_audit,
    }
