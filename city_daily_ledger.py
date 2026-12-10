"""Persistent ledger for platform city daily pollutant observations.

============================================================================
模块整体结构与职责（教学导读）
============================================================================

本模块是"城市日均值长期台账"的读写与维护库。generate_daily_charts.py 的
build_live_payload() 在阶段3/阶段4 用它来：
  下载平台城市日均值 → 合入台账(merge_source) → 按需切换审核口径(月度审核) →
  物化出可计算的日值序列(materialize) → 导出 Excel 供人工查看/修正。

它不负责"下载"和"出图"，只负责"台账数据本身"的持久化与口径管理。

【台账的顶层结构】(由 new_ledger() 建立)
  version                台账格式版本号(=1)
  updated_at             上次保存时间
  records                {城市: {日期: {raw: {values...}, reviewed: {values...}}}}
                         —— 同一城市同一天可同时存"原始值"和"审核值"两份来源
  monthly_review_records {月份: {status, refresh_required, review_due_date, ...}}
                         —— 记录每月"是否已完成审核切换"，用显式标记而非从数据推断
  change_history         每次合并时"值发生改变"的变更记录列表

【主要函数分类】
  基础读写      new_ledger / load_ledger / save_ledger
  数据合并      merge_source / _normalized_values
  月度审核      record_pending_monthly_review / has_completed_monthly_review /
                monthly_review_refresh_required / record_completed_monthly_review /
                _next_month_review_due
  数据物化      materialize（把 raw/reviewed 按口径拼成有效序列）
  人工修正      apply_manual_corrections / apply_excel_manual_overrides /
                import_excel_manual_overrides
  Excel 交互    export_excel_view（导出台账 Excel；调用 Node.js 脚本）

【关键业务规则】
  - 原始值(raw)与审核值(reviewed)分开存储，不互相覆盖；
  - 每月10日起"上月及更早"改用审核值，本月恒用原始值（口径切换）；
  - 审核是否完成用 monthly_review_records 的显式标记判断，绝不从数据行推断；
  - 所有磁盘写入尽量"原子化"（先写临时文件再 replace），避免中途失败损坏台账。
============================================================================
"""

from __future__ import annotations

# —— 标准库 ——
import json  # 台账的 JSON 序列化/反序列化（loads/dumps）
import math  # math.isclose：人工修正时"浮点近似相等"判断
import os  # os.open/os.getpid/os.write：导出 Excel 时做文件锁
import shutil  # shutil.which：查找系统里的 node 可执行文件
import subprocess  # 启动 Node.js 脚本（导入人工值/导出 Excel）
import time  # time.monotonic/time.sleep：导出 Excel 时的锁等待与超时
from copy import deepcopy  # 深拷贝台账值，避免修改时污染共享的嵌套字典
from datetime import date, datetime, timezone  # 日期/时间/时区类型
from pathlib import Path  # 面向对象的路径处理
from typing import Iterable  # 类型标注：可迭代对象

# —— 项目内部模块 ——
from data_paths import system_ledger_root  # 计算台账相关文件的系统根目录


POLLUTANT_KEYS = ("pm25", "o3", "aqi")  # 台账管理的三项污染物键名


# [BEGINNER-GUIDE] 类 CityDailyLedgerError
# 作用：本模块的专用异常类型，继承自 RuntimeError（运行时异常）。
#       当台账格式错误、数据不完整、缺导出器/导入器等"台账相关"错误时抛出，
#       让调用方（如 generate_daily_charts.py）能统一捕获并转成用户可见提示。
class CityDailyLedgerError(RuntimeError):
    """Raised when the persistent city daily ledger is incomplete or invalid."""


# [BEGINNER-GUIDE] 函数 new_ledger()
# 作用：返回一个"空台账"的初始结构（顶层各键的默认值），
#       是 load_ledger 在"文件还不存在"时的兜底结果。
# 返回结果：dict，含 version/updated_at/records/monthly_review_records/change_history 五个键。
def new_ledger() -> dict[str, object]:
    return {
        "version": 1,
        "updated_at": None,
        "records": {},
        "monthly_review_records": {},
        "change_history": [],
    }


# [BEGINNER-GUIDE] 函数 load_ledger()
# 作用：从磁盘读取台账 JSON；文件不存在时返回空台账(new_ledger)。
#       读取后校验 version 是否为 1、records 是否为字典，并补齐可缺省的键。
# 谁调用：generate_daily_charts.py 的 build_live_payload（阶段3读台账）。
# 输入 path：台账 JSON 文件路径。
# 返回结果：台账 dict（可能为新建空台账）。
# 外部行为：读取 JSON 文件。
def load_ledger(path: Path) -> dict[str, object]:
    # 步骤1：台账文件还不存在（首次运行）→ 返回一个空台账结构，不报错。
    if not path.is_file():
        return new_ledger()
    # 步骤2：文件存在则读入并反序列化为 dict。
    payload = json.loads(path.read_text(encoding="utf-8"))
    # 步骤3：校验格式——version 必须是 1，records 必须是字典；不满足就说明文件损坏/版本不符，抛错。
    if payload.get("version") != 1 or not isinstance(payload.get("records"), dict):
        raise CityDailyLedgerError(f"城市日值台账格式不正确：{path}")
    # 步骤4：补齐两个可选键的默认值（旧版台账可能没有），保证后续代码访问不报 KeyError。
    payload.setdefault("change_history", [])
    payload.setdefault("monthly_review_records", {})
    return payload


# [BEGINNER-GUIDE] 函数 save_ledger()
# 作用：把台账"原子地"写回磁盘：先写带进程号后缀的临时文件，再 replace 到正式路径，
#       避免写一半失败时损坏旧文件（原子替换）。
# 谁调用：generate_daily_charts.py 的 build_live_payload（合并/审核更新后保存）。
# 输入：path 台账路径；ledger 台账 dict（会被修改 updated_at 字段）。
# 返回结果：无。
# 外部行为：写磁盘文件（含更新 updated_at 时间戳）。
def save_ledger(path: Path, ledger: dict[str, object]) -> None:
    """Atomically replace the ledger after a successful source merge."""
    # 步骤1：确保父目录存在（parent.mkdir(parents=True) 会连带创建缺失的中间目录）。
    path.parent.mkdir(parents=True, exist_ok=True)
    # 步骤2：先把"当前时间"写进 updated_at 字段（带时区的 UTC 时间转本地时间）。
    ledger["updated_at"] = datetime.now(timezone.utc).astimezone().isoformat()
    # 步骤3：构造临时文件路径——在正式后缀后再加".{进程号}.tmp"，避免并发运行时临时文件重名。
    temporary = path.with_suffix(path.suffix + f".{os.getpid()}.tmp")
    # 步骤4：把台账序列化为 JSON 写入临时文件（ensure_ascii=False 保留中文，indent=2 便于人读）。
    temporary.write_text(
        json.dumps(ledger, ensure_ascii=False, indent=2), encoding="utf-8"
    )
    # 步骤5：用 replace 把临时文件原子地替换成正式文件——要么整体成功，要么旧文件原样保留。
    temporary.replace(path)


# [BEGINNER-GUIDE] 函数 _normalized_values()
# 作用：把一条监测记录的三个污染物值规整成 {pm25,o3,aqi} → float 或 None 的标准字典。
#       None 保持 None，其余转 float，确保台账里数值类型一致。
# 谁调用：merge_source（合并来源前规整每条记录）。
# 返回结果：规整后的值字典。
def _normalized_values(record: dict[str, float | None]) -> dict[str, float | None]:
    return {
        key: None if record.get(key) is None else float(record[key])
        for key in POLLUTANT_KEYS
    }


# [BEGINNER-GUIDE] 函数 _next_month_review_due()
# 作用：计算某个月"审核切换的到期日"——即次月10日（跨年时正确进位到次年1月10日）。
#       这是"每月10日起上月改用审核值"规则的日期来源。
# 谁调用：record_pending_monthly_review / record_completed_monthly_review（填 review_due_date）。
# 返回结果：次月10日（date）。
def _next_month_review_due(month_start: date) -> date:
    if month_start.month == 12:
        return date(month_start.year + 1, 1, 10)
    return date(month_start.year, month_start.month + 1, 10)


# [BEGINNER-GUIDE] 函数 record_pending_monthly_review()
# 作用：给台账里某个"原始值月份"登记一条"待审核(pending)"标记，记下最晚原始日期、
#       审核到期日(=次月10日)等。若该月已登记为 completed（完成）则直接返回原记录不再改。
# 谁调用：merge_source（合并原始值后，为涉及的月份登记待审核）。
# 输入：ledger 台账（原地修改 monthly_review_records）；month_start 该月首日；
#       latest_raw_date 该月最晚原始日期；source_file 原始数据来源文件。
# 返回结果：登记后的月份审核记录 dict。
def record_pending_monthly_review(
    ledger: dict[str, object],
    *,
    month_start: date,
    latest_raw_date: date,
    source_file: Path,
) -> dict[str, object]:
    """Ensure a raw month has an explicit pending-review flag in the ledger."""
    # 步骤1：用月份字符串（如"2026-10"）作为键，取出该月的审核记录槽。
    key = month_start.strftime("%Y-%m")
    records = ledger.setdefault("monthly_review_records", {})
    existing = records.get(key)
    # 步骤2：如果该月已登记为 completed（完成），说明审核已做过，直接返回原记录、不再改动。
    if isinstance(existing, dict) and existing.get("status") == "completed":
        return existing
    updated_at = datetime.now(timezone.utc).astimezone().isoformat()
    # 步骤3：构造"待审核"记录——保留已有字段（若有），覆盖状态为 pending，
    #        并记下审核到期日(次月10日)、最晚原始日期、来源文件等。
    record = {
        **(existing if isinstance(existing, dict) else {}),
        "month": key,
        "status": "pending",
        "refresh_required": True,
        "review_due_date": _next_month_review_due(month_start).isoformat(),
        "latest_raw_date": latest_raw_date.isoformat(),
        "last_raw_update_at": updated_at,
        "raw_source_file": str(source_file.resolve()),
        "completed_at": None,
    }
    # 步骤4：写回该月记录槽，返回该记录。
    records[key] = record
    return record


# [BEGINNER-GUIDE] 函数 merge_source()
# 作用：把一份平台导出的城市日均数据合并进台账。source_kind 区分"原始(raw)"或
#       "审核(reviewed)"，二者分存于 records[城市][日期][raw|reviewed]，互不覆盖。
#       值发生变化时把旧值/新值记入 change_history；合并原始值后为涉及月份登记"待审核"。
# 谁调用：generate_daily_charts.py 的 build_live_payload（阶段3合并原始值、阶段4合并审核值）。
# 输入：ledger 台账（原地修改）；daily 待合并数据；source_kind "raw"/"reviewed"；source_file 来源文件。
# 关键点：
#   records[城市][日期] 是 {raw: 快照, reviewed: 快照} 结构，快照含 values/downloaded_at/source_file；
#   previous 为 None→inserted；值与上次不同→changed(记历史)；相同→unchanged。
# 返回结果：合并统计 dict（source_kind/source_file/inserted/changed/unchanged），供审计。
def merge_source(
    ledger: dict[str, object],
    daily: dict[str, dict[date, dict[str, float | None]]],
    *,
    source_kind: str,
    source_file: Path,
) -> dict[str, object]:
    """Merge one raw/reviewed platform export and retain changed-value history."""
    # 步骤1：校验 source_kind 只能是 raw 或 reviewed，否则直接抛 ValueError（编程错误）。
    if source_kind not in {"raw", "reviewed"}:
        raise ValueError("source_kind must be raw or reviewed")
    # 步骤2：记录本次合并时间，并取出 records / change_history（不存在则用 setdefault 建空结构）。
    merged_at = datetime.now(timezone.utc).astimezone().isoformat()
    records = ledger.setdefault("records", {})
    history = ledger.setdefault("change_history", [])
    # 步骤3：初始化三个计数器和"各原始值月份→最晚日期"的映射。
    inserted = changed = unchanged = 0
    raw_month_latest: dict[date, date] = {}
    # 步骤4：遍历每个城市、每天的观测记录，逐条合并。
    for city, observations in daily.items():
        city_records = records.setdefault(city, {})
        for observation_date, observation in observations.items():
            # 4.1 取该城市该日期的记录槽（dict），规整三个污染物值为标准 float/None。
            day_record = city_records.setdefault(observation_date.isoformat(), {})
            values = _normalized_values(observation)
            # 4.2 取出该来源之前的快照（第一次合并则为 None），准备与本次比对。
            previous = day_record.get(source_kind)
            # 4.3 构造本次要写入的快照：值 + 下载时间 + 来源文件路径。
            snapshot = {
                "values": values,
                "downloaded_at": merged_at,
                "source_file": str(source_file.resolve()),
            }
            # 4.4 三分类统计：首次出现→inserted；值变了→changed（并把新旧值记入 history）；没变→unchanged。
            if previous is None:
                inserted += 1
            elif previous.get("values") != values:
                changed += 1
                history.append(
                    {
                        "city": city,
                        "date": observation_date.isoformat(),
                        "source_kind": source_kind,
                        "changed_at": merged_at,
                        "previous_values": deepcopy(previous.get("values")),
                        "new_values": deepcopy(values),
                        "source_file": str(source_file.resolve()),
                    }
                )
            else:
                unchanged += 1
            # 4.5 把快照写回该来源槽位（raw 或 reviewed，互不覆盖）。
            day_record[source_kind] = snapshot
            # 4.6 若合并的是原始值，更新"该月最晚原始日期"，供下面登记待审核。
            if source_kind == "raw":
                month_start = observation_date.replace(day=1)
                raw_month_latest[month_start] = max(
                    observation_date,
                    raw_month_latest.get(month_start, observation_date),
                )
    # 步骤5：为每个涉及的原始值月份登记"待审核"标记（触发后续每月10日审核切换）。
    for month_start, latest_raw_date in raw_month_latest.items():
        record_pending_monthly_review(
            ledger,
            month_start=month_start,
            latest_raw_date=latest_raw_date,
            source_file=source_file,
        )
    # 步骤6：返回本次合并的统计结果，供上层写审计文件。
    return {
        "source_kind": source_kind,
        "source_file": str(source_file.resolve()),
        "inserted": inserted,
        "changed": changed,
        "unchanged": unchanged,
    }


# [BEGINNER-GUIDE] 函数 missing_dates()
# 作用：检查指定日期区间内，是否每个城市每天都存在指定来源(raw/reviewed)的数据，
#       返回所有"缺失"的日期列表。
# 谁调用：generate_daily_charts.py 的 build_live_payload（校验审核段/原始段是否完整）。
# 输入：ledger 台账；cities 城市集合；start_date/end_date 区间；source_kind 来源。
# 关键点：用 any(...) 判断"任一城市在某天缺该来源"；日期用 toordinal()+1 逐天推进。
# 返回结果：缺失日期列表（空列表表示完整）。
def missing_dates(
    ledger: dict[str, object],
    *,
    cities: Iterable[str],
    start_date: date,
    end_date: date,
    source_kind: str,
) -> list[date]:
    records = ledger.get("records", {})
    missing: list[date] = []
    day = start_date
    # 逐天遍历 [start_date, end_date] 区间，检查是否"所有城市"都有该来源的数据。
    while day <= end_date:
        day_key = day.isoformat()
        # any(...) 判断：只要有一个城市在这一天缺少 source_kind，就视为该天缺失。
        if any(
            source_kind not in records.get(city, {}).get(day_key, {})
            for city in cities
        ):
            missing.append(day)
        # 日期 +1 天（用 toordinal 转成整数序数再加 1，再转回 date）。
        day = day.fromordinal(day.toordinal() + 1)
    return missing


# [BEGINNER-GUIDE] 函数 has_completed_monthly_review()
# 作用：判断某月是否"已完成审核切换"（看 monthly_review_records 里的显式 status 标记）。
# 谁调用：generate_daily_charts.py（供判断是否需要下载审核值）。
# 返回结果：bool（该月记录存在且 status=="completed"）。
def has_completed_monthly_review(
    ledger: dict[str, object], *, month_start: date
) -> bool:
    record = ledger.get("monthly_review_records", {}).get(
        month_start.strftime("%Y-%m")
    )
    return isinstance(record, dict) and record.get("status") == "completed"


# [BEGINNER-GUIDE] 函数 monthly_review_refresh_required()
# 作用：判断某月"是否需要刷新审核数据"——只依据台账里的显式标记
#       （status==pending 且 refresh_required 且当前日期已过审核到期日），
#       绝不从数据行本身推断（数据齐全不等于审核已完成）。
# 谁调用：generate_daily_charts.py 的 build_live_payload（阶段4判断是否下载上月审核值）。
# 返回结果：bool。
def monthly_review_refresh_required(
    ledger: dict[str, object], *, month_start: date, as_of_date: date
) -> bool:
    """Read the explicit ledger flag; never infer review state from data rows."""
    # 步骤1：取该月的审核记录；没有记录（dict 之外的类型）说明从没登记过，无需刷新。
    record = ledger.get("monthly_review_records", {}).get(
        month_start.strftime("%Y-%m")
    )
    if not isinstance(record, dict):
        return False
    # 步骤2：解析审核到期日（次月10日），判断"是否需要刷新"需同时满足三个条件：
    #        状态为 pending、refresh_required 为 True、当前日期已到到期日。
    due = date.fromisoformat(str(record["review_due_date"]))
    return (
        record.get("status") == "pending"
        and record.get("refresh_required") is True
        and as_of_date >= due
    )


# [BEGINNER-GUIDE] 函数 record_completed_monthly_review()
# 作用：在完整性检查通过后，把某月登记为"审核已完成(completed)"，记录审核区间、
#       覆盖天数、城市数、来源文件等，供后续口径切换读取。
# 谁调用：generate_daily_charts.py 的 build_live_payload（阶段4确认审核数据完整后）。
# 输入：ledger 台账（原地修改）；month_start/month_end 审核区间；source_file 审核来源文件；
#       city_count 城市数；record_origin 记录来源标签。
# 返回结果：写好的月份审核完成记录 dict。
def record_completed_monthly_review(
    ledger: dict[str, object],
    *,
    month_start: date,
    month_end: date,
    source_file: Path,
    city_count: int,
    record_origin: str = "monthly_refresh",
) -> dict[str, object]:
    """Write an explicit review completion record after completeness checks."""
    # 步骤1：取该月的月份键和已有记录（若无则为空 dict，稍后合并保留）。
    key = month_start.strftime("%Y-%m")
    existing = ledger.setdefault("monthly_review_records", {}).get(key)
    # 步骤2：构造"审核完成"记录——保留旧字段，覆盖状态为 completed、refresh_required 为 False，
    #        并记录审核区间、覆盖天数、城市数、来源文件等，供后续口径切换读取。
    record = {
        **(existing if isinstance(existing, dict) else {}),
        "month": month_start.strftime("%Y-%m"),
        "status": "completed",
        "refresh_required": False,
        "review_due_date": _next_month_review_due(month_start).isoformat(),
        "completed_at": datetime.now(timezone.utc).astimezone().isoformat(),
        "period_start": month_start.isoformat(),
        "period_end": month_end.isoformat(),
        "covered_days": (month_end - month_start).days + 1,
        "city_count": city_count,
        "source_kind": "reviewed",
        "record_origin": record_origin,
        "source_file": str(source_file.resolve()),
    }
    # 步骤3：写回该月记录槽并返回。
    ledger["monthly_review_records"][key] = record
    return record


# [BEGINNER-GUIDE] 函数 materialize()
# 作用：把台账"物化"成可直接计算的有效日值序列——按口径规则，日期 >= raw_start 用
#       原始值(raw)，之前用审核值(reviewed)，逐城市逐天拼出最终 {城市: {日期: 值}}。
#       这正是 generate_daily_charts.py 里 daily 变量的来源。
# 谁调用：generate_daily_charts.py 的 build_live_payload（物化 daily）。
# 输入：ledger 台账；cities 城市集合；start_date/end_date 区间；raw_start 原始段起始日。
# 关键点：对每一天选 raw 或 reviewed；缺失任一城市/日期/来源就收集到 missing，
#         最后统一抛 CityDailyLedgerError（宁可失败也不给不完整结果）。
# 返回结果：{城市: {日期: {pm25,o3,aqi}}}。
def materialize(
    ledger: dict[str, object],
    *,
    cities: Iterable[str],
    start_date: date,
    end_date: date,
    raw_start: date,
) -> dict[str, dict[date, dict[str, float | None]]]:
    """Build the effective series using reviewed history and raw recent data."""
    records = ledger.get("records", {})
    result: dict[str, dict[date, dict[str, float | None]]] = {}
    missing: list[str] = []
    # 遍历每个城市，为其拼接"有效日值序列"。
    for city in cities:
        city_result: dict[date, dict[str, float | None]] = {}
        day = start_date
        while day <= end_date:
            # 关键口径：日期 >= raw_start 用原始值(raw)，之前用审核值(reviewed)。
            source_kind = "raw" if day >= raw_start else "reviewed"
            snapshot = records.get(city, {}).get(day.isoformat(), {}).get(source_kind)
            # 该来源缺失就记入 missing，稍后统一报错；存在则深拷贝其值（避免改到台账原数据）。
            if snapshot is None:
                missing.append(f"{city}/{day}/{source_kind}")
            else:
                city_result[day] = deepcopy(snapshot["values"])
            day = day.fromordinal(day.toordinal() + 1)
        result[city] = city_result
    # 有任何缺失就抛错（宁可失败也不返回不完整结果），并展示前 5 项 + 总数。
    if missing:
        sample = "、".join(missing[:5])
        suffix = "等" if len(missing) > 5 else ""
        raise CityDailyLedgerError(f"城市日值台账缺少{sample}{suffix}，共{len(missing)}项。")
    return result


# [BEGINNER-GUIDE] 函数 apply_manual_corrections()
# 作用：读取"人工质控修正文件"，把已批准的人工修正应用到 daily 上（只改当年且不晚于统计日）。
#       应用前严格核对：台账现值必须等于修正值或"认可的原值集合"之一，否则抛错
#       （防止把修正套到已被平台更新的数据上）。
# 谁调用：generate_daily_charts.py 的 build_payload_from_prepared_daily_data。
# 输入：daily 城市日均数据（原地修改）；corrections_path 修正文件；target_date 统计日。
# 返回结果：已应用修正列表（每个 dict 附 source_value 与 status）。
# 外部行为：读取修正 JSON 文件。
def apply_manual_corrections(
    daily: dict[str, dict[date, dict[str, float | None]]],
    *,
    corrections_path: Path,
    target_date: date,
) -> list[dict[str, object]]:
    """Apply explicitly approved corrections after raw/reviewed source selection."""
    # 步骤1：修正文件不存在就说明没有人工修正，直接返回空列表。
    if not corrections_path.is_file():
        return []
    payload = json.loads(corrections_path.read_text(encoding="utf-8"))
    applied: list[dict[str, object]] = []
    # 步骤2：遍历每条修正记录。
    for item in payload.get("corrections", []):
        correction_date = date.fromisoformat(str(item["date"]))
        # 2.1 只处理"当年、且不晚于统计日"的修正；其他年份或未来日期跳过。
        if correction_date.year != target_date.year or correction_date > target_date:
            continue
        city = str(item["city"])
        pollutant = str(item["pollutant"])
        corrected = float(item["corrected_value"])
        # 2.2 构造"认可的原值集合"：默认只有 original_value，可能还有多个 accepted_original_values。
        accepted = {
            float(value)
            for value in item.get(
                "accepted_original_values", [item["original_value"]]
            )
        }
        # 2.3 取出 daily 里对应城市/日期/污染物的现值；找不到就抛错。
        record = daily.get(city, {}).get(correction_date)
        if record is None or record.get(pollutant) is None:
            raise CityDailyLedgerError(
                f"人工修正找不到对应台账值：{city}/{correction_date}/{pollutant}。"
            )
        # 2.4 严格核对：现值必须≈修正值，或≈认可原值集合里的某个值（math.isclose 容忍浮点误差）。
        #       否则说明台账已被平台更新过，套用旧修正会出错，直接抛错。
        actual = float(record[pollutant])
        if not math.isclose(actual, corrected, abs_tol=1e-9) and not any(
            math.isclose(actual, value, abs_tol=1e-9) for value in accepted
        ):
            raise CityDailyLedgerError(
                f"人工修正与台账来源值不一致：{city}/{correction_date}/{pollutant}={actual}。"
            )
        # 2.5 核对通过，把现值改成修正值，并记录这条修正（附 source_value 和 status）。
        record[pollutant] = corrected
        applied.append({**item, "source_value": actual, "status": "applied"})
    return applied


# [BEGINNER-GUIDE] 函数 import_excel_manual_overrides()
# 作用：调用 Node.js 导入器，从"年度台账 Excel"里读取用户在表格中手工填入的修正值，
#       输出到 overrides_path 指定的 JSON，供后续 apply_excel_manual_overrides 使用。
#       它是"数据源刷新之前"的第一步（docstring 里的 before source refresh）——
#       先把人工改过的值抢救出来存成 JSON，避免后面下载/合并新数据时把人工修改冲掉。
# 谁调用：generate_daily_charts.py 的 build_live_payload（阶段3下载数据之前调用）。
# 输入：project_dir 项目根目录；ledger_path 台账 JSON；corrections_path 质控修正 JSON；
#       overrides_path 人工值输出 JSON（导入器会写入这里）；year 年份；
#       workbook_path 台账 Excel 路径（不传时按 year 自动拼）。
# 返回结果：导入结果 dict（含 overrides/change_history/status="imported"）。
# 外部行为：启动 Node.js 子进程读 Excel、写 JSON；Excel 尚未创建时返回 workbook_not_created。
def import_excel_manual_overrides(
    *,
    project_dir: Path,
    ledger_path: Path,
    corrections_path: Path,
    overrides_path: Path,
    year: int,
    workbook_path: Path | None = None,
) -> dict[str, object]:
    """Read user edits from the annual ledger workbook before source refresh."""
    # 步骤1：确定台账 Excel 的路径。没显式传入时，按约定拼成
    #        项目根/空气质量数据台账/{year}/所有地市日数据更新台账_{year}.xlsx。
    workbook_path = workbook_path or (
        project_dir
        / "空气质量数据台账"
        / str(year)
        / f"所有地市日数据更新台账_{year}.xlsx"
    )
    # 步骤2：台账 Excel 还不存在（比如当年第一次运行）就没有人工修改可读，
    #        直接返回一个"未创建"状态，不报错，让上层流程继续走下载。
    if not workbook_path.is_file():
        return {"overrides": [], "change_history": [], "status": "workbook_not_created"}
    # 步骤3：定位负责"从 Excel 读人工值"的 Node.js 脚本 importer。
    #        它不在 Python 里做，是因为读 .xlsx 需要解析 Excel 内部结构，项目统一交给 Node 侧处理。
    importer = (
        project_dir
        / "chart_runtime"
        / "ledger_export_runtime"
        / "import_city_daily_manual_overrides.mjs"
    )
    if not importer.is_file():
        raise CityDailyLedgerError(f"缺少城市日值台账人工值导入器：{importer}")
    # 步骤4：找可用的 Node.js 可执行文件——优先用项目自带的 node.exe，否则用系统 PATH 里的 node。
    bundled_node = (
        Path.home()
        / ".cache"
        / "codex-runtimes"
        / "codex-primary-runtime"
        / "dependencies"
        / "node"
        / "bin"
        / "node.exe"
    )
    node = str(bundled_node) if bundled_node.is_file() else shutil.which("node")
    if not node:
        raise CityDailyLedgerError("没有找到Node.js，无法读取城市日值台账Excel。")
    # 步骤5：把"Excel/台账/修正/输出"四个文件路径通过环境变量传给 Node 脚本
    #        （跨语言传参的常用方式：子进程读环境变量，而不是命令行参数）。
    environment = os.environ.copy()
    environment.update(
        {
            "CITY_LEDGER_XLSX": str(workbook_path.resolve()),
            "CITY_LEDGER_JSON": str(ledger_path.resolve()),
            "CITY_CORRECTIONS_JSON": str(corrections_path.resolve()),
            "CITY_MANUAL_OVERRIDES_JSON": str(overrides_path.resolve()),
        }
    )
    # 步骤6：启动 Node 导入器。capture_output=True 捕获其标准输出/错误；
    #        check=False 表示"返回码非0不抛异常"，改由下面自己判断，以便给出中文提示。
    completed = subprocess.run(
        [node, str(importer)],
        cwd=project_dir,
        env=environment,
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
        check=False,
    )
    # 步骤7：导入失败（返回码非0）或没产出 overrides_path 文件，就取 Node 输出的末 500 字符
    #        作为原因抛出。提示用户先保存并关闭 Excel——因为 Excel 占用文件时导入会失败。
    if completed.returncode != 0 or not overrides_path.is_file():
        detail = (completed.stderr or completed.stdout).strip()
        raise CityDailyLedgerError(
            "读取城市日值台账人工修改失败。请先保存并关闭Excel后重试："
            f"{detail[-500:]}"
        )
    # 步骤8：读回导入器写好的 JSON，补一个 status="imported" 标记后返回，
    #        交给上层后续的 apply_excel_manual_overrides 使用。
    result = json.loads(overrides_path.read_text(encoding="utf-8"))
    result["status"] = "imported"
    return result


# [BEGINNER-GUIDE] 函数 apply_excel_manual_overrides()
# 作用：把"Excel 台账人工确认值"以最高优先级应用到 daily 上（覆盖前面所有来源值）。
#       只处理当年、不晚于统计日（且不早于 start_date，若有）的记录。
# 谁调用：generate_daily_charts.py 的 build_payload_from_prepared_daily_data。
# 输入：daily 城市日均数据（原地修改）；overrides_path 人工值 JSON；target_date 统计日。
# 返回结果：已应用覆盖列表（每个 dict 附 value_before_excel_override 与 status）。
# 外部行为：读取人工值 JSON 文件。
def apply_excel_manual_overrides(
    daily: dict[str, dict[date, dict[str, float | None]]],
    *,
    overrides_path: Path,
    target_date: date,
    start_date: date | None = None,
) -> list[dict[str, object]]:
    """Apply Excel-managed effective values with the highest priority."""
    # 步骤1：人工值文件不存在就说明没有 Excel 人工确认，直接返回空列表。
    if not overrides_path.is_file():
        return []
    payload = json.loads(overrides_path.read_text(encoding="utf-8"))
    applied: list[dict[str, object]] = []
    # 步骤2：遍历每条人工覆盖记录。
    for item in payload.get("overrides", []):
        override_date = date.fromisoformat(str(item["date"]))
        # 2.1 只处理"当年、不晚于统计日"的记录；有 start_date 时还要"不早于 start_date"。
        if override_date.year != target_date.year or override_date > target_date:
            continue
        if start_date is not None and override_date < start_date:
            continue
        city = str(item["city"])
        pollutant = str(item["pollutant"])
        # 2.2 取出 daily 里对应记录；找不到就抛错。
        record = daily.get(city, {}).get(override_date)
        if record is None or pollutant not in record:
            raise CityDailyLedgerError(
                f"Excel台账人工值找不到对应数据：{city}/{override_date}/{pollutant}。"
            )
        # 2.3 记录覆盖前的旧值，然后用人工确认值覆盖（人工值优先级最高）。
        previous_value = record[pollutant]
        record[pollutant] = float(item["confirmed_value"])
        # 2.4 记录这条覆盖（附覆盖前的值 + status 标记）。
        applied.append(
            {
                **item,
                "value_before_excel_override": previous_value,
                "status": "applied_from_excel_ledger",
            }
        )
    return applied


# [BEGINNER-GUIDE] 函数 export_excel_view()
# 作用：把台账 JSON 导出为人类可读的年度 Excel（调用 Node.js 导出脚本），
#       供用户在表格里查看/手工修正。导出时用"文件锁"(lock 文件)防止并发写冲突。
# 谁调用：generate_daily_charts.py 的 build_live_payload（阶段3/4 后导出台账 Excel）。
# 输入：project_dir 项目根；ledger_path 台账 JSON；corrections_path 修正 JSON；year 年份。
# 关键点：
#   1) 输出到 空气质量数据台账/{year}/所有地市日数据更新台账_{year}.xlsx；
#   2) os.open(..., O_CREAT|O_EXCL) 创建锁文件；锁被占则等待，超过180秒或锁文件过旧(>900s)则处理；
#   3) 通过环境变量把台账/修正/输出路径传给 Node 导出脚本；
#   4) 写"台账Excel更新日志.txt"，returncode!=0 或输出不存在则抛错；
#   5) finally 释放锁（关文件描述符+删锁文件）。
# 返回结果：导出的 xlsx 路径（Path）。
# 外部行为：启动 Node.js 子进程写 Excel；创建/删除锁文件；写日志。
def export_excel_view(
    *,
    project_dir: Path,
    ledger_path: Path,
    corrections_path: Path,
    year: int,
) -> Path:
    """Export the persistent JSON ledger as a human-readable annual workbook."""
    # 步骤1：定位 Node.js 导出脚本 exporter，不存在则抛错。
    exporter = (
        project_dir
        / "chart_runtime"
        / "ledger_export_runtime"
        / "export_city_daily_ledger.mjs"
    )
    if not exporter.is_file():
        raise CityDailyLedgerError(f"缺少城市日值台账Excel导出器：{exporter}")
    # 步骤2：找 node 可执行文件（优先项目自带 node.exe，否则系统 PATH 里的 node）。
    bundled_node = (
        Path.home()
        / ".cache"
        / "codex-runtimes"
        / "codex-primary-runtime"
        / "dependencies"
        / "node"
        / "bin"
        / "node.exe"
    )
    node = str(bundled_node) if bundled_node.is_file() else shutil.which("node")
    if not node:
        raise CityDailyLedgerError("没有找到Node.js，无法更新城市日值台账Excel。")
    # 步骤3：确定输出 xlsx 路径，并确保其父目录存在。
    output = (
        project_dir
        / "空气质量数据台账"
        / str(year)
        / f"所有地市日数据更新台账_{year}.xlsx"
    )
    output.parent.mkdir(parents=True, exist_ok=True)
    # 步骤4：加"文件锁"防止并发写冲突——用 O_CREAT|O_EXCL 原子创建 .lock 文件；
    #        谁先创建成功谁获得锁，其余进程轮询等待（每 0.25s 重试，最多 180s）。
    lock_path = output.with_suffix(output.suffix + ".lock")
    lock_descriptor: int | None = None
    deadline = time.monotonic() + 180
    while lock_descriptor is None:
        try:
            lock_descriptor = os.open(
                lock_path, os.O_CREAT | os.O_EXCL | os.O_WRONLY
            )
            os.write(lock_descriptor, f"pid={os.getpid()}".encode("ascii"))
        except FileExistsError:
            # 锁已存在：若锁文件超过 900 秒没更新（视为残留死锁），删掉重试；否则等待或超时抛错。
            if lock_path.exists() and time.time() - lock_path.stat().st_mtime > 900:
                lock_path.unlink(missing_ok=True)
                continue
            if time.monotonic() >= deadline:
                raise CityDailyLedgerError("等待城市日值台账Excel更新锁超时。")
            time.sleep(0.25)
    # 步骤5：通过环境变量把台账/修正/输出路径和年份传给 Node 导出脚本。
    environment = os.environ.copy()
    environment.update(
        {
            "CITY_LEDGER_JSON": str(ledger_path.resolve()),
            "CITY_CORRECTIONS_JSON": str(corrections_path.resolve()),
            "CITY_LEDGER_XLSX": str(output.resolve()),
            "CITY_LEDGER_YEAR": str(year),
        }
    )
    # 步骤6：附加两个可选输入——县区台账 JSON（存在才传）和人工确认 JSON（来自 system_ledger_root）。
    ledger_root = system_ledger_root(project_dir)  # 来自 data_paths 模块：台账系统根目录
    county_ledger = ledger_root / "景德镇县区日值更新台账.json"
    if county_ledger.is_file():
        environment["COUNTY_LEDGER_JSON"] = str(county_ledger.resolve())
    manual_overrides = ledger_root / "所有地市日数据人工确认.json"
    environment["CITY_MANUAL_OVERRIDES_JSON"] = str(manual_overrides.resolve())
    try:
        # 步骤7：启动 Node 导出脚本，写日志，returncode!=0 或输出不存在则抛错。
        completed = subprocess.run(
            [node, str(exporter)],
            cwd=project_dir,
            env=environment,
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            check=False,
        )
        (output.parent / "台账Excel更新日志.txt").write_text(
            completed.stdout + completed.stderr, encoding="utf-8"
        )
        if completed.returncode != 0 or not output.is_file():
            detail = (completed.stderr or completed.stdout).strip()
            raise CityDailyLedgerError(f"城市日值台账Excel更新失败：{detail[-500:]}")
        return output
    finally:
        # 步骤8：无论成功失败，释放锁（关文件描述符 + 删锁文件），避免死锁阻塞后续运行。
        if lock_descriptor is not None:
            os.close(lock_descriptor)
        lock_path.unlink(missing_ok=True)
