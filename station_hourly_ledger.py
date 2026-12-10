"""Continuous, de-duplicated hourly ledger for Jingdezhen's four stations.

============================================================================
模块定位与职责（教学导读）
============================================================================

本模块维护"景德镇四国控站的小时值台账"——按站点、按小时、按 6 项污染物保存
连续、去重的小时数据。它是 generate_daily_charts.py 阶段6（四站31小时热力图）的数据来源。

【与城市日值台账(city_daily_ledger.py)的区别】
  1. 时间粒度是"小时"而非"日"；
  2. 存 6 项污染物（PM2.5/PM10/SO2/NO2/CO/O3）而非只 pm25/o3/aqi；
  3. 每个污染物单元格保存"原始值 + 质控标记 + 人工动作 + 有效值"四层信息；
  4. 支持人工质控动作（normal 保留 / exclude 剔除 / replace 替换）。

【台账顶层结构】(由 _new_ledger 建立)
  records          {站点: {小时时间: {pollutants: {污染物: 单元格}, latest_source_export, ...}}}
  official_exports {导出哈希: {cached_file, start_time, end_time, ...}}  官方导出登记
  source_registry  {源文件路径: {size, mtime_ns, sha256, ...}}           源文件去重登记
  change_history  值变化/人工动作的审计记录

【单元格结构】(关键，_pollutant_cell 建立)
  value / heatmap_value / raw_numeric / raw_text  原始值相关的多种表示
  quality_flag / quality_marker                   平台质控标记（如 H/TSL/PM）
  manual_action (normal/exclude/replace) + manual_value + manual_note   人工质控
  effective_value                                  最终生效值（渲染只用这个）

【主要函数分类】
  基础读写      _new_ledger / load_hourly_ledger / save_hourly_ledger / station_hourly_workbook_path
  人工质控      import_excel_manual_quality_actions / export_station_hourly_manual_workbook /
                apply_manual_quality_actions / effective_hourly_value
  解析          parse_four_station_official_export / _read_xls_matrix / _find_header / _column / _parse_hour
  合并          merge_hourly_records / import_four_station_official_export
  查询/物化     query_hourly_records / hourly_window_status / build_hourly_payload_from_ledger /
                get_hourly_payload_offline / expected_window_hours
  窗口获取      acquire_four_station_hourly_window（本地优先，否则下载完整窗口）
============================================================================
"""

from __future__ import annotations

import hashlib
import json
import math
import os
import re
import shutil
import subprocess
from copy import deepcopy
from datetime import date, datetime, time, timedelta, timezone
from pathlib import Path
from typing import Callable, Iterable, Sequence

import xlrd

from official_report_cache import is_official_xls   # 来自官方报表缓存模块：判断是否官方 BIFF8 Excel


POLLUTANTS = ("PM2.5", "PM10", "SO2", "NO2", "CO", "O3")   # 六项常规污染物
MANUAL_ACTIONS = ("normal", "exclude", "replace")          # 三种人工质控动作


# [BEGINNER-GUIDE] 类 StationHourlyLedgerError
# 作用：四站小时台账的专用异常，继承 RuntimeError。当台账格式错误、官方导出无法安全入账、
#       窗口数据不完整、缺导出器等时抛出。
class StationHourlyLedgerError(RuntimeError):
    """Raised when an official station-hour export cannot safely enter the ledger."""


# [BEGINNER-GUIDE] 函数 _new_ledger()
# 作用：返回空小时台账的初始结构。
# 返回结果：dict。
def _new_ledger() -> dict[str, object]:
    return {
        "version": 1,
        "updated_at": None,
        "records": {},
        "official_exports": {},
        "source_registry": {},
        "change_history": [],
    }


# [BEGINNER-GUIDE] 函数 load_hourly_ledger()
# 作用：读小时台账 JSON；文件不存在返回空台账；读取后校验格式、补齐可选键，
#       并对每个污染物单元格做字段回填（_normalize_ledger_cell）。
# 谁调用：import_four_station_official_export、build_hourly_payload_from_ledger 等。
# 返回结果：台账 dict。
# 外部行为：读取 JSON 文件。
def load_hourly_ledger(path: Path) -> dict[str, object]:
    if not path.is_file():
        return _new_ledger()
    payload = json.loads(path.read_text(encoding="utf-8"))
    if payload.get("version") != 1 or not isinstance(payload.get("records"), dict):
        raise StationHourlyLedgerError(f"四站小时台账格式不正确：{path}")
    # 补齐可选键。
    payload.setdefault("official_exports", {})
    payload.setdefault("source_registry", {})
    payload.setdefault("change_history", [])
    # 逐单元格做字段回填（补齐 raw_numeric/quality_marker/effective_value 等派生字段）。
    for station_records in payload["records"].values():
        for record in station_records.values():
            for cell in record.get("pollutants", {}).values():
                _normalize_ledger_cell(cell)
    return payload


# [BEGINNER-GUIDE] 函数 save_hourly_ledger()
# 作用：原子写回小时台账（先写临时文件再 replace）。
# 返回结果：无；副作用是写 JSON 文件。
def save_hourly_ledger(path: Path, ledger: dict[str, object]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    ledger["updated_at"] = datetime.now(timezone.utc).astimezone().isoformat()
    temporary = path.with_suffix(path.suffix + f".{os.getpid()}.tmp")
    temporary.write_text(
        json.dumps(ledger, ensure_ascii=False, indent=2), encoding="utf-8"
    )
    temporary.replace(path)


# [BEGINNER-GUIDE] 函数 station_hourly_workbook_path()
# 作用：按项目根和年份拼接"四站小时值台账 Excel"的路径。
# 返回结果：Excel 路径（Path）。
def station_hourly_workbook_path(project_dir: Path, year: int) -> Path:
    return (
        project_dir
        / "空气质量数据台账"
        / str(year)
        / f"景德镇四国控站小时值台账_{year}.xlsx"
    )


# [BEGINNER-GUIDE] 函数 _bundled_node()
# 作用：找 node 可执行文件（优先项目自带 node.exe，否则系统 PATH 里的 node）。
# 返回结果：node 路径字符串；找不到抛 StationHourlyLedgerError。
def _bundled_node() -> str:
    bundled = (
        Path.home()
        / ".cache"
        / "codex-runtimes"
        / "codex-primary-runtime"
        / "dependencies"
        / "node"
        / "bin"
        / "node.exe"
    )
    node = str(bundled) if bundled.is_file() else shutil.which("node")
    if not node:
        raise StationHourlyLedgerError("没有找到Node.js，无法读写四站小时人工Excel台账。")
    return node


# [BEGINNER-GUIDE] 函数 import_excel_manual_quality_actions()
# 作用：调用 Node 导入器，从"四站小时人工 Excel 台账"里读取用户在表格中填的三个人工列
#       （动作 normal/exclude/replace + 替换值 + 备注），再由 Python 据此计算有效值并应用。
# 谁调用：generate_daily_charts.py 的 build_live_payload（阶段6读小时人工值）。
# 输入：project_dir 项目根；ledger_path 小时台账 JSON；year 年份；workbook_path Excel 路径（缺省按年拼）。
# 返回结果：导入结果 dict（changed/unchanged/active_actions/status）。
# 外部行为：启动 Node 子进程读 Excel、写临时 JSON；有变更时写回台账。
def import_excel_manual_quality_actions(
    *,
    project_dir: Path,                    # 项目根目录。
    ledger_path: Path,                    # 小时台账 JSON 路径。
    year: int,                            # 年份。
    workbook_path: Path | None = None,    # 人工 Excel 路径（缺省按年拼）。
) -> dict[str, object]:
    """Read only the three manual columns, then let Python form effective values."""
    # 步骤1：确定 Excel 路径；文件不存在（首次运行）则返回"未创建"状态。
    workbook_path = workbook_path or station_hourly_workbook_path(project_dir, year)
    if not workbook_path.is_file():
        return {
            "status": "workbook_not_created",
            "source_workbook": str(workbook_path.resolve()),
            "changed": 0,
            "unchanged": 0,
            "active_actions": [],
        }
    if not ledger_path.is_file():
        raise StationHourlyLedgerError(f"缺少景德镇四国控站小时长期台账：{ledger_path}")
    # 步骤2：定位 Node 导入器，准备临时导入 JSON 路径。
    importer = (
        project_dir
        / "chart_runtime"
        / "ledger_export_runtime"
        / "import_station_hourly_manual_ledger.mjs"
    )
    if not importer.is_file():
        raise StationHourlyLedgerError(f"缺少四站小时人工Excel导入器：{importer}")
    import_json = ledger_path.with_suffix(f".manual-import-{os.getpid()}.json")
    # 步骤3：通过环境变量把 Excel/台账/临时输出路径传给 Node 导入器。
    environment = os.environ.copy()
    environment.update(
        {
            "STATION_HOURLY_LEDGER_XLSX": str(workbook_path.resolve()),
            "STATION_HOURLY_LEDGER_JSON": str(ledger_path.resolve()),
            "STATION_HOURLY_MANUAL_IMPORT_JSON": str(import_json.resolve()),
        }
    )
    try:
        # 步骤4：启动 Node 导入器；失败或没产出临时 JSON 则抛错。
        completed = subprocess.run(
            [_bundled_node(), str(importer)],
            cwd=project_dir,
            env=environment,
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            check=False,
        )
        if completed.returncode != 0 or not import_json.is_file():
            detail = (completed.stderr or completed.stdout).strip()
            raise StationHourlyLedgerError(
                "读取四站小时人工Excel台账失败。请先保存并关闭Excel后重试："
                f"{detail[-700:]}"
            )
        # 步骤5：读回导入结果，加载台账并应用人工动作；有变更才写回。
        imported = json.loads(import_json.read_text(encoding="utf-8"))
        ledger = load_hourly_ledger(ledger_path)
        result = apply_manual_quality_actions(
            ledger,
            imported.get("changes", []),
            source_workbook=workbook_path,
        )
        result["inspected_row_count"] = int(imported.get("inspected_row_count", 0))
        if result["changed"]:
            save_hourly_ledger(ledger_path, ledger)
        return result
    finally:
        # 步骤6：无论成败删除临时 JSON。
        import_json.unlink(missing_ok=True)


# [BEGINNER-GUIDE] 函数 export_station_hourly_manual_workbook()
# 作用：把小时台账导出为"原始值/人工动作/有效值"三列的 Excel（供人工质控），
#       表格本身不含业务公式，JSON 仍是机器数据源。
# 谁调用：generate_daily_charts.py 的 build_live_payload（阶段6导出手工工作簿）。
# 返回结果：导出的 xlsx 路径（Path）。
# 外部行为：启动 Node 子进程写 Excel。
def export_station_hourly_manual_workbook(
    *,
    project_dir: Path,                    # 项目根目录。
    ledger_path: Path,                    # 小时台账 JSON 路径。
    year: int,                            # 年份。
    workbook_path: Path | None = None,    # 输出 Excel 路径（缺省按年拼）。
    preview_path: Path | None = None,     # 预览输出路径（可选）。
) -> Path:
    """Export raw/manual/effective columns; the workbook contains no business formulas."""
    # 步骤1：校验台账存在，定位导出脚本与输出路径。
    if not ledger_path.is_file():
        raise StationHourlyLedgerError(f"缺少景德镇四国控站小时长期台账：{ledger_path}")
    output = workbook_path or station_hourly_workbook_path(project_dir, year)
    exporter = (
        project_dir
        / "chart_runtime"
        / "ledger_export_runtime"
        / "export_station_hourly_manual_ledger.mjs"
    )
    if not exporter.is_file():
        raise StationHourlyLedgerError(f"缺少四站小时人工Excel导出器：{exporter}")
    output.parent.mkdir(parents=True, exist_ok=True)
    # 步骤2：通过环境变量把台账/输出/年份（可选预览）传给 Node 导出脚本。
    environment = os.environ.copy()
    environment.update(
        {
            "STATION_HOURLY_LEDGER_JSON": str(ledger_path.resolve()),
            "STATION_HOURLY_LEDGER_XLSX": str(output.resolve()),
            "STATION_HOURLY_LEDGER_YEAR": str(year),
        }
    )
    if preview_path is not None:
        environment["STATION_HOURLY_LEDGER_PREVIEW"] = str(preview_path.resolve())
    # 步骤3：启动 Node 导出脚本；returncode!=0 或输出不存在则抛错。
    completed = subprocess.run(
        [_bundled_node(), str(exporter)],
        cwd=project_dir,
        env=environment,
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
        check=False,
    )
    if completed.returncode != 0 or not output.is_file():
        detail = (completed.stderr or completed.stdout).strip()
        raise StationHourlyLedgerError(f"四站小时人工Excel台账更新失败：{detail[-700:]}")
    return output


# [BEGINNER-GUIDE] 函数 _normalize()
# 作用：把文本规整成统一格式（下标/全角符号→半角、去空格换行、转大写），供表头匹配用。
# 返回结果：规整后的字符串。
def _normalize(value: object) -> str:
    return (
        str(value or "")
        .strip()
        .replace("₂", "2")
        .replace("₃", "3")
        .replace("₅", "5")
        .replace("（", "(")
        .replace("）", ")")
        .replace(" ", "")
        .replace("\n", "")
        .replace("\r", "")
        .upper()
    )


# [BEGINNER-GUIDE] 函数 _read_xls_matrix()
# 作用：把 .xls 读成二维列表。
# 返回结果：list[list[object]]。
def _read_xls_matrix(path: Path) -> list[list[object]]:
    workbook = xlrd.open_workbook(path, on_demand=True)
    try:
        sheet = workbook.sheet_by_index(0)
        return [sheet.row_values(index) for index in range(sheet.nrows)]
    finally:
        workbook.release_resources()


# [BEGINNER-GUIDE] 函数 _find_header()
# 作用：在前 20 行定位"表头行"（同时含 站点/时间/六污染物）。
# 返回结果：元组 (表头行号, 规整后的表头列表)；找不到抛 StationHourlyLedgerError。
def _find_header(matrix: Sequence[Sequence[object]]) -> tuple[int, list[str]]:
    required = ("站点", "时间", *POLLUTANTS)
    for index, row in enumerate(matrix[:20]):
        normalized = [_normalize(value) for value in row]
        if all(any(key in value for value in normalized) for key in required):
            return index, normalized
    raise StationHourlyLedgerError("官方小时Excel缺少站点、时间或六污染物字段。")


# [BEGINNER-GUIDE] 函数 _column()
# 作用：在表头里定位字段列号（支持多个候选名，任一匹配即可）。
# 返回结果：列号（int）；找不到抛 StationHourlyLedgerError。
def _column(headers: Sequence[str], *keys: str) -> int:
    matches = [
        index
        for index, header in enumerate(headers)
        if any(key == header or key in header for key in keys)
    ]
    if not matches:
        raise StationHourlyLedgerError(f"官方小时Excel找不到字段：{'/'.join(keys)}")
    return matches[0]


# [BEGINNER-GUIDE] 函数 _parse_hour()
# 作用：把时间文本解析成 datetime（取前四个数字为年月日时）。
# 返回结果：datetime；失败返回 None。
def _parse_hour(value: object) -> datetime | None:
    parts = [int(item) for item in re.findall(r"\d+", str(value or ""))]
    if len(parts) < 4:
        return None
    try:
        return datetime(parts[0], parts[1], parts[2], parts[3])
    except ValueError:
        return None


# [BEGINNER-GUIDE] 函数 _plain_number()
# 作用：只接受"纯数值"——布尔、非数字文本、非有限数一律返回 None。
#       这是"热力图值"的来源：带标值（如 526(H)）不会被当作纯数字。
# 返回结果：float 或 None。
def _plain_number(value: object) -> float | None:
    if isinstance(value, bool):
        return None
    if isinstance(value, (int, float)):
        number = float(value)
        return number if math.isfinite(number) else None
    text = str(value or "").strip()
    if not text:
        return None
    try:
        number = float(text)
    except ValueError:
        return None
    return number if math.isfinite(number) else None


# [BEGINNER-GUIDE] 函数 _reported_number()
# 作用：先从文本直接解析纯数字；失败则用正则"抠"出第一个数字（用于带标记的数值）。
# 返回结果：float 或 None。
def _reported_number(value: object) -> float | None:
    direct = _plain_number(value)
    if direct is not None:
        return direct
    match = re.search(r"[-+]?(?:\d+(?:\.\d*)?|\.\d+)", str(value or ""))
    if match is None:
        return None
    number = float(match.group(0))
    return number if math.isfinite(number) else None


# [BEGINNER-GUIDE] 函数 _pollutant_cell()
# 作用：把报表里一个污染物单元格的值，解析成结构化的"单元格 dict"——
#       同时保留原始文本、纯数字值、质控标记，并计算有效值。这是台账单元格的统一结构。
# 谁调用：parse_four_station_official_export（解析官方小时导出时）。
# 返回结果：单元格 dict（含 value/heatmap_value/raw_numeric/raw_text/quality_flag/manual_*/effective_value）。
def _pollutant_cell(value: object) -> dict[str, object]:
    raw_text = str(value if value is not None else "").strip()
    plain = _plain_number(value)            # 纯数字（热力图用）
    reported = _reported_number(value)      # 报告数字（能抠出数字）
    marker: str | None = None
    # 若无法作为纯数字，则把"数字之外的部分"识别为质控标记（如 526(H) 里的 "(H)"）。
    if plain is None and raw_text:
        match = re.search(r"[-+]?(?:\d+(?:\.\d*)?|\.\d+)", raw_text)
        if match is None:
            marker = raw_text
        else:
            marker = (raw_text[: match.start()] + raw_text[match.end() :]).strip() or None
    cell = {
        "value": reported,
        "heatmap_value": plain,
        "raw_numeric": plain,
        "raw_text": raw_text,
        "quality_flag": marker,
        "quality_marker": marker,
        "is_plain_numeric": plain is not None,
        "manual_action": "normal",
        "manual_value": None,
        "manual_note": "",
    }
    cell["effective_value"] = effective_hourly_value(cell)
    return cell


# [BEGINNER-GUIDE] 函数 _normalize_manual_action()
# 作用：把人工动作文本规整成三种合法值之一（normal/exclude/replace），非法则抛错。
# 返回结果：规整后的动作字符串。
def _normalize_manual_action(value: object) -> str:
    action = str(value or "normal").strip().lower()
    if not action:
        action = "normal"
    if action not in MANUAL_ACTIONS:
        raise StationHourlyLedgerError(
            f"小时人工动作只允许normal/exclude/replace，收到：{value}"
        )
    return action


# [BEGINNER-GUIDE] 函数 _finite_manual_number()
# 作用：把人工替换值解析成有效数字；空值返回 None，非法数字抛错。
# 返回结果：float 或 None。
def _finite_manual_number(value: object) -> float | None:
    if value is None or value == "":
        return None
    number = _plain_number(value)
    if number is None:
        raise StationHourlyLedgerError(f"小时人工替换值不是有效数字：{value}")
    return number


# [BEGINNER-GUIDE] 函数 effective_hourly_value()
# 作用：根据单元格的"人工动作"计算最终生效值——这是渲染时唯一应该读取的值：
#       exclude→None；replace→用人工值；normal→用原始数值。
# 谁调用：_pollutant_cell、_normalize_ledger_cell、build_hourly_payload_from_ledger 等。
# 返回结果：float 或 None。
def effective_hourly_value(cell: dict[str, object]) -> float | None:
    """Compute the sole effective value; renderers never re-apply audit actions."""
    action = _normalize_manual_action(cell.get("manual_action"))
    if action == "exclude":
        return None
    if action == "replace":
        value = _finite_manual_number(cell.get("manual_value"))
        if value is None:
            raise StationHourlyLedgerError("小时人工动作replace缺少manual_value。")
        return value
    raw_numeric = cell.get("raw_numeric", cell.get("heatmap_value"))
    return _plain_number(raw_numeric)


# [BEGINNER-GUIDE] 函数 _normalize_ledger_cell()
# 作用：对台账里已存的单元格做"字段回填"——补齐派生字段（raw_numeric/quality_marker/
#       manual_value/manual_note/effective_value），但不改动平台原始字段。
#       用于加载旧版台账时向前兼容（旧台账可能缺某些字段）。
# 返回结果：无（原地修改 cell）。
def _normalize_ledger_cell(cell: dict[str, object]) -> None:
    """Backfill Stage-3 fields without altering the preserved platform raw fields."""
    cell.setdefault("raw_numeric", cell.get("heatmap_value"))
    cell.setdefault("quality_marker", cell.get("quality_flag"))
    cell["manual_action"] = _normalize_manual_action(cell.get("manual_action"))
    cell.setdefault("manual_value", None)
    cell.setdefault("manual_note", "")
    cell["effective_value"] = effective_hourly_value(cell)


# [BEGINNER-GUIDE] 函数 _raw_cell_snapshot()
# 作用：提取单元格里"平台原始字段"的快照（深拷贝），用于比对两次导入的原始值是否变化。
# 返回结果：原始字段快照 dict。
def _raw_cell_snapshot(cell: dict[str, object]) -> dict[str, object]:
    return {
        key: deepcopy(cell.get(key))
        for key in (
            "value",
            "heatmap_value",
            "raw_numeric",
            "raw_text",
            "quality_flag",
            "quality_marker",
            "is_plain_numeric",
        )
    }


# [BEGINNER-GUIDE] 函数 apply_manual_quality_actions()
# 作用：把"人工质控动作"应用到台账里已有的原始单元格上，并保留审计记录。
#       每个动作定位到 站点/时间/污染物 的单元格，更新其 manual_action/manual_value/
#       manual_note/effective_value，值变化则记入 change_history。
# 谁调用：import_excel_manual_quality_actions（导入人工值后应用）。
# 返回结果：应用结果 dict（changed/unchanged/active_actions/status）。
def apply_manual_quality_actions(
    ledger: dict[str, object],
    actions: Sequence[dict[str, object]],
    *,
    source_workbook: Path,
    imported_at: str | None = None,
) -> dict[str, object]:
    """Apply only manual columns to existing raw cells and preserve an audit trail."""
    applied_at = imported_at or datetime.now(timezone.utc).astimezone().isoformat()
    history = ledger.setdefault("change_history", [])
    changed = unchanged = 0
    current_actions: list[dict[str, object]] = []
    for item in actions:
        station = str(item.get("station", "")).strip()
        observation_time = str(item.get("observation_datetime", "")).strip()
        pollutant = str(item.get("pollutant", "")).strip().upper()
        try:
            cell = ledger["records"][station][observation_time]["pollutants"][pollutant]
        except KeyError as exc:
            raise StationHourlyLedgerError(
                "小时人工记录找不到对应raw："
                f"{station}/{observation_time}/{pollutant}"
            ) from exc
        action = _normalize_manual_action(item.get("manual_action"))
        manual_value = _finite_manual_number(item.get("manual_value"))
        if action == "replace" and manual_value is None:
            raise StationHourlyLedgerError(
                f"小时人工动作replace缺少替换值：{station}/{observation_time}/{pollutant}"
            )
        if action != "replace":
            manual_value = None
        note = str(item.get("manual_note", "") or "").strip()
        previous = {
            "manual_action": _normalize_manual_action(cell.get("manual_action")),
            "manual_value": cell.get("manual_value"),
            "manual_note": str(cell.get("manual_note", "") or ""),
            "effective_value": effective_hourly_value(cell),
        }
        cell["manual_action"] = action
        cell["manual_value"] = manual_value
        cell["manual_note"] = note
        cell["effective_value"] = effective_hourly_value(cell)
        current = {
            "manual_action": action,
            "manual_value": manual_value,
            "manual_note": note,
            "effective_value": cell["effective_value"],
        }
        if previous == current:
            unchanged += 1
        else:
            changed += 1
            history.append(
                {
                    "change_type": "manual_hourly_quality_control",
                    "station": station,
                    "time": observation_time,
                    "pollutant": pollutant,
                    "changed_at": applied_at,
                    "raw_text": cell.get("raw_text"),
                    "raw_numeric": cell.get("raw_numeric"),
                    "quality_marker": cell.get("quality_marker"),
                    "previous_manual": previous,
                    "new_manual": current,
                    "source_workbook": str(source_workbook.resolve()),
                }
            )
        if action != "normal" or manual_value is not None or note:
            current_actions.append(
                {
                    "station": station,
                    "observation_datetime": observation_time,
                    "pollutant": pollutant,
                    **current,
                }
            )
    return {
        "status": "imported",
        "source_workbook": str(source_workbook.resolve()),
        "changed": changed,
        "unchanged": unchanged,
        "active_actions": current_actions,
    }


# [BEGINNER-GUIDE] 函数 parse_four_station_official_export()
# 作用：解析一份官方四站小时导出 .xls，保留原始文本和质控标记，输出结构化记录列表。
# 谁调用：import_four_station_official_export（入账前解析）。
# 返回结果：list[dict]，每条含 station/time/pollutants（每个污染物是一个 _pollutant_cell 单元格）。
def parse_four_station_official_export(
    path: Path,
    *,
    expected_stations: Sequence[str],
) -> list[dict[str, object]]:
    """Parse an untouched official XLS and preserve raw text/quality markers."""
    if not is_official_xls(path):
        raise StationHourlyLedgerError(f"不是平台官方导出的BIFF8 Excel：{path}")
    matrix = _read_xls_matrix(path)
    header_index, headers = _find_header(matrix)
    station_index = _column(headers, "站点", "站点名称")
    time_index = _column(headers, "时间", "数据时间")
    pollutant_indexes = {
        pollutant: _column(headers, pollutant) for pollutant in POLLUTANTS
    }
    expected_set = set(expected_stations)
    observed_stations: set[str] = set()
    seen: set[tuple[str, datetime]] = set()
    records: list[dict[str, object]] = []
    for row in matrix[header_index + 1 :]:
        if max(station_index, time_index, *pollutant_indexes.values()) >= len(row):
            continue
        station = str(row[station_index]).strip()
        observation_time = _parse_hour(row[time_index])
        if not station or observation_time is None:
            continue
        observed_stations.add(station)
        if station not in expected_set:
            continue
        key = (station, observation_time)
        if key in seen:
            raise StationHourlyLedgerError(
                f"官方小时Excel存在重复记录：{station}/{observation_time.isoformat()}"
            )
        seen.add(key)
        records.append(
            {
                "station": station,
                "time": observation_time.isoformat(),
                "pollutants": {
                    pollutant: _pollutant_cell(row[column])
                    for pollutant, column in pollutant_indexes.items()
                },
            }
        )
    if observed_stations != expected_set:
        missing = sorted(expected_set - observed_stations)
        unexpected = sorted(observed_stations - expected_set)
        details = []
        if missing:
            details.append("缺少" + "、".join(missing))
        if unexpected:
            details.append("包含非目标站" + "、".join(unexpected[:5]))
        raise StationHourlyLedgerError(
            "官方小时Excel站点范围不是景德镇四国控站：" + "；".join(details)
        )
    if not records:
        raise StationHourlyLedgerError("官方小时Excel没有可入账的四站小时记录。")
    return records


# [BEGINNER-GUIDE] 函数 _sha256()
# 作用：计算文件 SHA-256（1MB 分块），用于文件内容去重。
# 返回结果：哈希字符串。
def _sha256(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as stream:
        for chunk in iter(lambda: stream.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


# [BEGINNER-GUIDE] 函数 merge_hourly_records()
# 作用：按"站点+小时"把解析出的记录合并进台账；新导入覆盖旧值，变化记入审计。
#       合并时会保留旧单元格上的人工动作（manual_action/value/note），只更新平台原始值。
# 谁调用：import_four_station_official_export。
# 返回结果：统计 dict（inserted/changed/unchanged）。
def merge_hourly_records(
    ledger: dict[str, object],
    records: Sequence[dict[str, object]],
    *,
    export_id: str,
    imported_at: str,
) -> dict[str, int]:
    """Merge by station+actual hour; newer imports win and changes are audited."""
    inserted = changed = unchanged = 0
    ledger_records = ledger.setdefault("records", {})
    history = ledger.setdefault("change_history", [])
    for item in records:
        station = str(item["station"])
        observation_time = str(item["time"])
        station_records = ledger_records.setdefault(station, {})
        previous = station_records.get(observation_time)
        pollutants = deepcopy(item["pollutants"])
        for cell in pollutants.values():
            _normalize_ledger_cell(cell)
        if previous is None:
            inserted += 1
            source_exports = [export_id]
        else:
            source_exports = list(previous.get("source_exports", []))
            if export_id not in source_exports:
                source_exports.append(export_id)
            previous_pollutants = previous.get("pollutants", {})
            previous_raw = {
                key: _raw_cell_snapshot(cell)
                for key, cell in previous_pollutants.items()
            }
            new_raw = {
                key: _raw_cell_snapshot(cell) for key, cell in pollutants.items()
            }
            for pollutant, cell in pollutants.items():
                previous_cell = previous_pollutants.get(pollutant, {})
                cell["manual_action"] = _normalize_manual_action(
                    previous_cell.get("manual_action")
                )
                cell["manual_value"] = previous_cell.get("manual_value")
                cell["manual_note"] = str(
                    previous_cell.get("manual_note", "") or ""
                )
                cell["effective_value"] = effective_hourly_value(cell)
            if previous_raw == new_raw:
                unchanged += 1
            else:
                changed += 1
                history.append(
                    {
                        "change_type": "official_raw_update",
                        "station": station,
                        "time": observation_time,
                        "changed_at": imported_at,
                        "previous_pollutants": previous_raw,
                        "new_pollutants": new_raw,
                        "previous_source_export": previous.get("latest_source_export"),
                        "new_source_export": export_id,
                    }
                )
        station_records[observation_time] = {
            "pollutants": pollutants,
            "latest_source_export": export_id,
            "source_exports": source_exports,
            "updated_at": imported_at,
        }
    return {"inserted": inserted, "changed": changed, "unchanged": unchanged}


# [BEGINNER-GUIDE] 函数 import_four_station_official_export()
# 作用：把一份官方四站小时导出"解析、缓存、合并"进台账，且不改动源文件。
#       先用源文件指纹（大小+修改时间）判断是否已导入过；已导入则直接返回，
#       否则解析→缓存→合并→登记官方导出与源文件注册→写回台账。
# 谁调用：acquire_four_station_hourly_window（下载后）、bootstrap/import_manual（归档导入）。
# 返回结果：导入结果 dict（status/already_imported 或 imported 等）。
def import_four_station_official_export(
    *,
    ledger_path: Path,
    cache_root: Path,
    source_path: Path,
    expected_stations: Sequence[str],
    origin: str,
) -> dict[str, object]:
    """Parse, cache and merge one official export without altering the source."""
    source_path = source_path.resolve()
    stat = source_path.stat()
    source_key = str(source_path)
    fingerprint = {"size": stat.st_size, "mtime_ns": stat.st_mtime_ns}
    ledger = load_hourly_ledger(ledger_path)
    previous_source = ledger["source_registry"].get(source_key)
    if isinstance(previous_source, dict) and all(
        previous_source.get(key) == value for key, value in fingerprint.items()
    ):
        cached = Path(str(previous_source.get("cached_file", "")))
        if cached.is_file():
            return {
                "status": "already_imported",
                "source_file": source_key,
                "cached_file": str(cached),
                "inserted": 0,
                "changed": 0,
                "unchanged": 0,
            }

    records = parse_four_station_official_export(
        source_path, expected_stations=expected_stations
    )
    digest = _sha256(source_path)
    cache_dir = cache_root.resolve() / "四国控站小时" / "official"
    cache_dir.mkdir(parents=True, exist_ok=True)
    cached_path = cache_dir / f"{digest[:16]}_{source_path.name}"
    if not cached_path.is_file():
        shutil.copy2(source_path, cached_path)
    imported_at = datetime.now(timezone.utc).astimezone().isoformat()
    summary = merge_hourly_records(
        ledger, records, export_id=digest, imported_at=imported_at
    )
    times = sorted(str(item["time"]) for item in records)
    ledger["official_exports"][digest] = {
        "sha256": digest,
        "cached_file": str(cached_path.resolve()),
        "original_source_file": source_key,
        "original_name": source_path.name,
        "origin": origin,
        "registered_at": imported_at,
        "start_time": times[0],
        "end_time": times[-1],
        "stations": list(expected_stations),
        "record_count": len(records),
    }
    ledger["source_registry"][source_key] = {
        **fingerprint,
        "sha256": digest,
        "cached_file": str(cached_path.resolve()),
        "imported_at": imported_at,
    }
    save_hourly_ledger(ledger_path, ledger)
    return {
        "status": "imported",
        "source_file": source_key,
        "cached_file": str(cached_path.resolve()),
        "export_id": digest,
        **summary,
    }


# [BEGINNER-GUIDE] 函数 expected_window_hours()
# 作用：生成四站小时窗口的 31 个期望时刻（统计日01时~次日07时），并校验窗口正确。
# 返回结果：list[datetime]（31 个整点）。
def expected_window_hours(start_date: date, end_date: date) -> list[datetime]:
    hours = [
        datetime.combine(start_date, time(hour=1)) + timedelta(hours=index)
        for index in range(31)
    ]
    if hours[-1] != datetime.combine(end_date, time(hour=7)):
        raise StationHourlyLedgerError("四站小时窗口必须为统计日01时至次日07时。")
    return hours


# [BEGINNER-GUIDE] 函数 query_hourly_records()
# 作用：按任意时间区间查询台账里的完整小时记录（供未来扩展使用的通用查询 API）。
# 返回结果：{站点: {时刻: 记录}}。
def query_hourly_records(
    ledger: dict[str, object],
    *,
    stations: Sequence[str],
    start_time: datetime,
    end_time: datetime,
) -> dict[str, dict[datetime, dict[str, object]]]:
    """Future-facing API: return full ledger records for an arbitrary range."""
    result: dict[str, dict[datetime, dict[str, object]]] = {}
    for station in stations:
        station_result: dict[datetime, dict[str, object]] = {}
        for time_key, record in ledger.get("records", {}).get(station, {}).items():
            observation_time = datetime.fromisoformat(time_key)
            if start_time <= observation_time <= end_time:
                station_result[observation_time] = deepcopy(record)
        result[station] = station_result
    return result


# [BEGINNER-GUIDE] 函数 hourly_window_status()
# 作用：检查台账里"某窗口（站点×31小时）"是否完整，返回缺失记录、来源文件等状态。
# 谁调用：build_hourly_payload_from_ledger、get_hourly_payload_offline、acquire_four_station_hourly_window。
# 返回结果：状态 dict（complete/record_complete/missing_records/source_exports 等）。
def hourly_window_status(
    ledger: dict[str, object],
    *,
    stations: Sequence[str],
    start_date: date,
    end_date: date,
    require_source_files: bool = True,
) -> dict[str, object]:
    hours = expected_window_hours(start_date, end_date)
    missing: list[dict[str, str]] = []
    export_ids: set[str] = set()
    for station in stations:
        station_records = ledger.get("records", {}).get(station, {})
        for observation_time in hours:
            record = station_records.get(observation_time.isoformat())
            if record is None:
                missing.append(
                    {"station": station, "time": observation_time.isoformat()}
                )
            elif record.get("latest_source_export"):
                export_ids.add(str(record["latest_source_export"]))
    cached_sources = []
    missing_source_exports = []
    exports = ledger.get("official_exports", {})
    for export_id in sorted(export_ids):
        item = exports.get(export_id)
        cached = Path(str(item.get("cached_file", ""))) if isinstance(item, dict) else Path()
        if isinstance(item, dict) and cached.is_file():
            cached_sources.append(str(cached.resolve()))
        else:
            missing_source_exports.append(export_id)
    record_complete = not missing
    return {
        "complete": record_complete and (
            not require_source_files or not missing_source_exports
        ),
        "record_complete": record_complete,
        "requires_source_files": require_source_files,
        "expected_record_count": len(stations) * len(hours),
        "missing_record_count": len(missing),
        "missing_records": missing,
        "source_exports": sorted(export_ids),
        "cached_source_files": cached_sources,
        "missing_source_exports": missing_source_exports,
    }


# [BEGINNER-GUIDE] 函数 build_hourly_payload_from_ledger()
# 作用：从台账构建"小时热力图"所需的出图数据（污染物→站点→31小时有效值序列）。
#       先校验窗口完整，再逐污染物、逐站点取出 effective_value。
# 谁调用：generate_daily_charts.py 的 build_live_payload（阶段6）、get_hourly_payload_offline。
# 返回结果：出图 payload 字典（start_date/end_date/stations/hours/pollutants/source）。
def build_hourly_payload_from_ledger(
    ledger: dict[str, object],
    *,
    stations: Sequence[str],
    start_date: date,
    end_date: date,
    require_source_files: bool = True,
) -> dict[str, object]:
    status = hourly_window_status(
        ledger,
        stations=stations,
        start_date=start_date,
        end_date=end_date,
        require_source_files=require_source_files,
    )
    if not status["complete"]:
        raise StationHourlyLedgerError(
            f"四站小时台账窗口不完整，缺少{status['missing_record_count']}条记录。"
        )
    hours = expected_window_hours(start_date, end_date)
    pollutants: dict[str, list[dict[str, object]]] = {}
    for pollutant in POLLUTANTS:
        pollutant_rows: list[dict[str, object]] = []
        for station in stations:
            station_records = ledger["records"][station]
            pollutant_rows.append(
                {
                    "station": station,
                    "values": [
                        effective_hourly_value(
                            station_records[item.isoformat()]["pollutants"][pollutant]
                        )
                        for item in hours
                    ],
                }
            )
        pollutants[pollutant] = pollutant_rows
    return {
        "start_date": start_date.isoformat(),
        "end_date": end_date.isoformat(),
        "stations": list(stations),
        "hours": [
            {"time": item.isoformat(), "label": f"{item:%H}时"} for item in hours
        ],
        "pollutants": pollutants,
        "source": "站点监测数据查询／小时值／景德镇四个十五五国控站",
    }


# [BEGINNER-GUIDE] 函数 get_hourly_payload_offline()
# 作用：只从台账记录读取一个完整窗口（绝不导入、绝不下载），供完全离线模式使用。
# 谁调用：daily_ledger_only.load_ledger_only_materials（离线取四站小时数据）。
# 返回结果：元组 (payload, 审计 dict)。
def get_hourly_payload_offline(
    *,
    ledger_path: Path,
    stations: Sequence[str],
    start_date: date,
    end_date: date,
) -> tuple[dict[str, object], dict[str, object]]:
    """Read a complete window from ledger records only; never imports or downloads."""
    if not ledger_path.is_file():
        raise StationHourlyLedgerError(f"缺少景德镇四国控站小时长期台账：{ledger_path}")
    ledger = load_hourly_ledger(ledger_path)
    status = hourly_window_status(
        ledger,
        stations=stations,
        start_date=start_date,
        end_date=end_date,
        require_source_files=False,
    )
    if not status["record_complete"]:
        samples = [
            f"{item['station']}/{item['time']}"
            for item in status["missing_records"][:5]
        ]
        suffix = "等" if status["missing_record_count"] > 5 else ""
        raise StationHourlyLedgerError(
            "景德镇四国控站小时长期台账窗口不完整，缺少"
            f"{'、'.join(samples)}{suffix}，共{status['missing_record_count']}条。"
        )
    payload = build_hourly_payload_from_ledger(
        ledger,
        stations=stations,
        start_date=start_date,
        end_date=end_date,
        require_source_files=False,
    )
    return payload, {
        "status": "read_continuous_hourly_ledger_offline",
        "offline": True,
        "downloaded": False,
        "ledger_file": str(ledger_path.resolve()),
        "window": status,
    }


# [BEGINNER-GUIDE] 函数 bootstrap_hourly_ledger_from_archives()
# 作用：从历史归档目录里扫描"四国控站小时值_*.xls"，批量导入以补齐台账（冷启动用）。
# 谁调用：acquire_four_station_hourly_window（获取窗口前先尝试从归档补齐）。
# 返回结果：统计 dict（candidate_count/imported/skipped）。
def bootstrap_hourly_ledger_from_archives(
    *,
    ledger_path: Path,
    cache_root: Path,
    archive_roots: Iterable[Path],
    expected_stations: Sequence[str],
) -> dict[str, object]:
    candidates: list[Path] = []
    for root in archive_roots:
        if root.is_dir():
            candidates.extend(root.rglob("四国控站小时值_*.xls"))
    candidates = sorted(
        {item.resolve() for item in candidates if item.is_file()},
        key=lambda item: (item.stat().st_mtime_ns, str(item)),
    )
    imported = skipped = 0
    for candidate in candidates:
        result = import_four_station_official_export(
            ledger_path=ledger_path,
            cache_root=cache_root,
            source_path=candidate,
            expected_stations=expected_stations,
            origin="existing_daily_archive",
        )
        if result["status"] == "already_imported":
            skipped += 1
        else:
            imported += 1
    return {"candidate_count": len(candidates), "imported": imported, "skipped": skipped}


# [BEGINNER-GUIDE] 函数 import_manual_hourly_exports()
# 作用：从手工目录导入所有"四国控站小时*.xls"文件（手工补数据用）。
# 谁调用：acquire_four_station_hourly_window。
# 返回结果：导入结果列表。
def import_manual_hourly_exports(
    *,
    ledger_path: Path,
    cache_root: Path,
    manual_directory: Path,
    expected_stations: Sequence[str],
) -> list[dict[str, object]]:
    if not manual_directory.is_dir():
        return []
    results = []
    for path in sorted(manual_directory.glob("四国控站小时*.xls")):
        results.append(
            import_four_station_official_export(
                ledger_path=ledger_path,
                cache_root=cache_root,
                source_path=path,
                expected_stations=expected_stations,
                origin="manual_official_export",
            )
        )
    return results


# [BEGINNER-GUIDE] 函数 _copy_window_sources()
# 作用：把窗口对应的官方原始文件复制到本次归档 destination（供追溯）。
# 返回结果：复制后的文件路径列表。
def _copy_window_sources(
    ledger: dict[str, object],
    *,
    status: dict[str, object],
    stations: Sequence[str],
    start_date: date,
    end_date: date,
    destination: Path,
) -> list[Path]:
    destination.parent.mkdir(parents=True, exist_ok=True)
    start_key = datetime.combine(start_date, time(hour=1)).isoformat()
    end_key = datetime.combine(end_date, time(hour=7)).isoformat()
    exports = ledger.get("official_exports", {})
    complete_exports = [
        item
        for item in exports.values()
        if isinstance(item, dict)
        and set(item.get("stations", [])) == set(stations)
        and str(item.get("start_time", "")) <= start_key
        and str(item.get("end_time", "")) >= end_key
        and Path(str(item.get("cached_file", ""))).is_file()
    ]
    complete_exports.sort(key=lambda item: str(item.get("registered_at", "")), reverse=True)
    source_paths = (
        [Path(str(complete_exports[0]["cached_file"]))]
        if complete_exports
        else [Path(item) for item in status["cached_source_files"]]
    )
    if not source_paths:
        raise StationHourlyLedgerError("四站小时台账有数据但找不到对应官方原始文件。")
    copied: list[Path] = []
    for index, source in enumerate(source_paths, start=1):
        target = (
            destination
            if index == 1
            else destination.with_name(
                f"{destination.stem}_缓存来源{index}{destination.suffix}"
            )
        )
        shutil.copy2(source, target)
        copied.append(target)
    return copied


# [BEGINNER-GUIDE] 函数 acquire_four_station_hourly_window()
# 作用：取得四站小时数据的"完整31小时窗口"——本地优先（先从归档/手工补齐，再查台账），
#       窗口完整就直接复用；否则才调 downloader 下载完整窗口并导入台账。
# 谁调用：generate_daily_charts.py 的 build_live_payload（阶段6）。
# 返回结果：三元组 (报表文件路径, payload, 来源审计 dict)。
def acquire_four_station_hourly_window(
    *,
    ledger_path: Path,
    cache_root: Path,
    archive_roots: Iterable[Path],
    manual_directory: Path,
    destination: Path,
    stations: Sequence[str],
    start_date: date,
    end_date: date,
    downloader: Callable[[Path], Path],
) -> tuple[Path, dict[str, object], dict[str, object]]:
    """Reuse a complete ledger window; otherwise safely download the full window."""
    bootstrap = bootstrap_hourly_ledger_from_archives(
        ledger_path=ledger_path,
        cache_root=cache_root,
        archive_roots=archive_roots,
        expected_stations=stations,
    )
    manual_imports = import_manual_hourly_exports(
        ledger_path=ledger_path,
        cache_root=cache_root,
        manual_directory=manual_directory,
        expected_stations=stations,
    )
    ledger = load_hourly_ledger(ledger_path)
    status_before = hourly_window_status(
        ledger, stations=stations, start_date=start_date, end_date=end_date
    )
    if status_before["complete"]:
        copied = _copy_window_sources(
            ledger,
            status=status_before,
            stations=stations,
            start_date=start_date,
            end_date=end_date,
            destination=destination,
        )
        payload = build_hourly_payload_from_ledger(
            ledger, stations=stations, start_date=start_date, end_date=end_date
        )
        return copied[0], payload, {
            "status": "reused_continuous_hourly_ledger",
            "downloaded": False,
            "bootstrap": bootstrap,
            "manual_import_count": len(manual_imports),
            "window_before": status_before,
            "archived_official_sources": [str(item.resolve()) for item in copied],
        }

    downloaded = downloader(destination)
    if downloaded.resolve() != destination.resolve():
        destination.parent.mkdir(parents=True, exist_ok=True)
        shutil.copy2(downloaded, destination)
    imported = import_four_station_official_export(
        ledger_path=ledger_path,
        cache_root=cache_root,
        source_path=destination,
        expected_stations=stations,
        origin="automatic_download",
    )
    ledger = load_hourly_ledger(ledger_path)
    status_after = hourly_window_status(
        ledger, stations=stations, start_date=start_date, end_date=end_date
    )
    if not status_after["complete"]:
        raise StationHourlyLedgerError(
            "四站小时官方文件已下载，但导入后窗口仍不完整："
            f"缺少{status_after['missing_record_count']}条。"
        )
    payload = build_hourly_payload_from_ledger(
        ledger, stations=stations, start_date=start_date, end_date=end_date
    )
    return destination, payload, {
        "status": "downloaded_full_window_as_safe_fallback",
        "downloaded": True,
        "bootstrap": bootstrap,
        "manual_import_count": len(manual_imports),
        "window_before": status_before,
        "window_after": status_after,
        "import": imported,
        "fallback_reason": "现有下载器按完整31小时窗口稳定导出；台账按站点+实际小时去重。",
        "archived_official_sources": [str(destination.resolve())],
    }
