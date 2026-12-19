# V2-08 详细设计：4 个平台报表解析函数真正迁入 `jingdezhen_air/portal/parsers.py`

## 一、基线与范围

- 仓库：`jingdezhen_briefing_refactor/`；分支 `v2-project`；HEAD `060be20`（已用只读 `git branch --show-current`、`git rev-parse --short HEAD` 核对）。
- 改前文件基线（SHA-256）：
  - `jingdezhen_air/portal/parsers.py`（11 行）：`dec921efc42b82da45f99df2c561b7d70dc1bdc0364ff288a930f928c1b0ab59`
  - `jingdezhen_air/workflows/briefing.py`（1183 行）：`08330afd3419acea6d0d97c1c6f4e617e63d917d7e3f24c679101c40f7fe615b`
  - `jingdezhen_air/workflows/daily_charts.py`（3230 行）：`874b400dd8f1ee6aa8fbeac11cfb749a7e85c48d2179d3a56c254be7f1bafb27`
- 目标：把 4 个 `.xls` 平台报表解析函数连同它们用到的常量、数据类、异常类、辅助函数搬进 `portal/parsers.py`，让 `portal/` 不再依赖 `workflows/`；两个 workflow 文件改为从 `portal.parsers` 导入，旧名称与对象身份保持不变。
- 严禁修改：`tests/` 全部文件、根目录兼容入口（`generate_briefing.py`、`generate_daily_charts.py` 等）、`weekly_charts.py`、`common/excel_io.py`、`config/`、`storage/`。不执行任何 Git 写操作。

## 二、目标函数定位与全部依赖

### 2.1 4 个目标函数（改前行号）

| 函数 | 所在文件与行号 | 行数 | 返回内容 |
| :--- | :--- | :---: | :--- |
| `read_baseline_records` | `workflows/briefing.py` L693–L730 | 38 | `dict[str, list[Observation]]`（读“数据源各地市”工作表） |
| `read_county_summaries` | `workflows/briefing.py` L806–L831 | 26 | `list[CountySummary]`（读区县导出表） |
| `parse_dust_accumulation` | `workflows/daily_charts.py` L1144–L1199 | 56 | `list[dict[str, float \| int \| str]]`（读剔沙同比表） |
| `parse_city_daily` | `workflows/daily_charts.py` L1202–L1252 | 51 | `dict[str, dict[date, dict[str, float \| None]]]`（读城市日均表） |

### 2.2 依赖清单与处理方式

| 依赖名称 | 原定义位置 | 被哪个目标函数使用 | 处理方式 | 迁移后来源 |
| :--- | :--- | :--- | :--- | :--- |
| `BriefingError` | `briefing.py` L94–L96 | 基线、区县 | 搬入 `parsers.py` | `parsers.BriefingError` |
| `DailyChartError` | `daily_charts.py` L181–L183 | 剔沙、城市日均 | 搬入 `parsers.py` | `parsers.DailyChartError` |
| `Observation` | `briefing.py` L98–L107 | 基线 | 搬入 `parsers.py` | `parsers.Observation` |
| `CountySummary` | `briefing.py` L136–L144 | 区县 | 搬入 `parsers.py` | `parsers.CountySummary` |
| `CITY_NAMES` | `briefing.py` L76–L88 | 基线、城市日均 | 搬入 `parsers.py` | `parsers.CITY_NAMES` |
| `TARGET_COUNTIES` | `briefing.py` L90 | 区县 | 搬入 `parsers.py` | `parsers.TARGET_COUNTIES` |
| `COUNTY_TIE_ORDER` | `briefing.py` L91 | 区县 | 搬入 `parsers.py` | `parsers.COUNTY_TIE_ORDER` |
| `CITY_SET` | `daily_charts.py` L130 | 城市日均 | 搬入 `parsers.py` | `parsers.CITY_SET` |
| `ALL_AREAS` | `daily_charts.py` L131 | 剔沙 | 搬入 `parsers.py` | `parsers.ALL_AREAS` |
| `parse_number` | `briefing.py` L194–L205 | 基线、区县 | 搬入 `parsers.py` | `parsers.parse_number` |
| `parse_exported_date` | `briefing.py` L208–L216 | 基线、城市日均 | 搬入 `parsers.py` | `parsers.parse_exported_date` |
| `normalize_text` | `daily_charts.py` L369–L386 | 剔沙、城市日均 | 搬入 `parsers.py` | `parsers.normalize_text` |
| `parse_flagged_number` | `daily_charts.py` L388–L397 | 剔沙、城市日均 | 搬入 `parsers.py` | `parsers.parse_flagged_number` |
| `_filled_parent_headers` | `daily_charts.py` L414–L425 | 剔沙 | 搬入 `parsers.py` | `parsers._filled_parent_headers` |
| `_find_dust_column` | `daily_charts.py` L1125–L1141 | 剔沙 | 搬入 `parsers.py`，并在 `daily_charts.py` 重新导出 | `parsers._find_dust_column` |
| `find_report_header_row` | `daily_charts.py` L410 | 城市日均 | 搬入 `parsers.py` | `parsers.find_report_header_row` |
| `find_report_column_index` | `daily_charts.py` L411 | 城市日均 | 搬入 `parsers.py` | `parsers.find_report_column_index` |
| `read_xls_matrix` | `common/excel_io.py` L12 | 区县、剔沙、城市日均 | 保持从底层导入 | `parsers.py` 直接导入 |
| `find_excel_header_row` / `find_excel_column_index` | `common/excel_io.py` L50 / L78 | 两个 `find_report_*` partial | 保持从底层导入 | `parsers.py` 直接导入 |
| `load_workbook` / `from_excel` | `openpyxl`（`briefing.py` L28–L29 导入） | 基线 | 保持外部库导入 | 只写进 `parsers.py` 导入区 |
| 标准库 `re` / `math` / `defaultdict` / `date` / `datetime` / `dataclass` / `partial` / `Path` / `Iterable` / `Sequence` | 各文件顶部 | 4 个函数共用 | 在 `parsers.py` 独立导入 | 仅依赖标准库 |

- 不迁移、留在原位的相邻内容：`TARGET_CITY_CODE`（`briefing.py` L89）、`parse_hourly_heatmap_number`（`daily_charts.py` L400）、`parse_hourly`、`parse_partial_hourly_for_forecast`、`_spike_exceeds` 等；它们仍依赖上述公共函数，改为从 `portal.parsers` 导入同一对象。
- `_filled_parent_headers` 只被 `parse_dust_accumulation` 使用，旧模块没有测试或代码导入它，因此只在 `parsers.py` 内保留，不在 `daily_charts.py` 重新导出；`_find_dust_column` 因 `tests/test_daily_charts.py` L26 有顶层导入，必须在 `daily_charts.py` 保留同名属性。

### 2.3 单向依赖保证

- `portal/parsers.py` 只导入：`math`、`re`、`collections.defaultdict`、`dataclasses.dataclass`、`datetime.date/datetime`、`functools.partial`、`pathlib.Path`、`typing.Iterable/Sequence`、`openpyxl.load_workbook`、`openpyxl.utils.datetime.from_excel`、`jingdezhen_air.common.excel_io` 的 3 个函数。
- 不出现 `from jingdezhen_air.workflows...`、`import generate_briefing/generate_daily_charts` 或任何延迟导入 workflow 的写法。
- `portal/__init__.py` 只有 1 行说明文字，导入 `portal.parsers` 不会触发 `portal.client`；`portal/client.py` 现有方法内延迟导入根目录 `generate_daily_charts`、`generate_briefing` 是 `tests/test_v2_portal.py` patch 兼容所需，本批不动。
- 依赖方向：`workflows/briefing.py`、`workflows/daily_charts.py` → `portal/parsers.py` → `common/excel_io.py`；无反向边。

## 三、改动方案

### 3.1 `jingdezhen_air/portal/parsers.py`（新实现，预计约 330–370 行）

按 5 个步骤区组织，每区前留 1 空行并写 `# ── X/5 ... ──`：
1. `# ── 1/5 公共错误、数据类与平台城市区县常量 ──`：`BriefingError`、`DailyChartError`、`Observation`、`CountySummary`、`CITY_NAMES`、`TARGET_COUNTIES`、`COUNTY_TIE_ORDER`、`CITY_SET`、`ALL_AREAS`；保留原字段和值，补齐中文 docstring 与真实样本。
2. `# ── 2/5 公共文本、数值与日期解析 ──`：`parse_number`、`parse_exported_date`、`normalize_text`、`parse_flagged_number`；函数体逐字搬运。
3. `# ── 3/5 报表表头与列定位 ──`：两个 `partial`（`find_report_header_row`、`find_report_column_index`），其后紧挨 `parse_dust_accumulation` 放置 `_filled_parent_headers`、`_find_dust_column`。
4. `# ── 4/5 区县汇总与审核基线读取 ──`：`read_baseline_records`、`read_county_summaries`。
5. `# ── 5/5 剔沙累计表与城市日值解析 ──`：`parse_dust_accumulation`、`parse_city_daily`。

- 4 个函数只搬位置，报错文案、字段名、返回值结构、循环顺序、判重规则一字不改；docstring 按规范补齐“参数说明 / 返回示例”，使用真实字段，例如 `parse_dust_accumulation` 的返回示例写成 `[{"city": "景德镇市", "pm25_current": 28.0, "pm25_prior": 30.0, "good_current": 99.2, "good_prior": 98.5, "pollution_days": 0}]`，不写省略号或 `{...}`。
- 引入注释与排版：模块首行 `# 导读：...` 后接中文 docstring；所有 `# ──` 步骤标记上方留 1 空行；行内 `#` 前恰好 2 个空格；顶层函数、类之间 2 空行，类内方法之间 1 空行；不留连续空行。
- 模块级 `__all__` 保持 `["parse_city_daily", "read_county_summaries", "read_baseline_records", "parse_dust_accumulation"]`（与现有一致，4 个名字均在列表中，满足 `tests/test_v2_portal.py` L86–L96）；公共依赖名称由 workflow 通过显式导入使用，不放进 `__all__`。

### 3.2 `jingdezhen_air/workflows/briefing.py`

- 删除原定义：`BriefingError`、`Observation`、`CountySummary`、`CITY_NAMES`、`TARGET_COUNTIES`、`COUNTY_TIE_ORDER`、`parse_number`、`parse_exported_date`、`read_baseline_records`、`read_county_summaries`。
- 在导入区新增（名字全部来自 `portal.parsers`，因此对外属性与旧定义是同一对象）：
  ```python
  from jingdezhen_air.portal.parsers import (
      CITY_NAMES,
      COUNTY_TIE_ORDER,
      TARGET_COUNTIES,
      BriefingError,
      CountySummary,
      Observation,
      parse_exported_date,
      parse_number,
      read_baseline_records,
      read_county_summaries,
  )
  ```
- 删除因此不再使用的导入：`math`、`openpyxl.load_workbook`、`openpyxl.utils.datetime.from_excel`；保留仍被其余代码使用的 `re`、`defaultdict`、`Decimal`、`xlrd`、`openpyxl` 之外依赖。`__all__` 仍为 `["main", "run", "parse_args"]`，不改。
- 其余函数对上述名称的调用点一行不改，例如 `run()` 内的 `read_baseline_records(...)`、`read_county_summaries(...)` 仍通过模块全局名字解析，单测 patch `generate_briefing.read_county_summaries` 继续生效。

### 3.3 `jingdezhen_air/workflows/daily_charts.py`

- 保留原 `from jingdezhen_air.workflows.briefing import (...)` 块不动：`CITY_NAMES`、`BriefingError`、`parse_exported_date`、`parse_number` 虽已搬走，但 `briefing.py` 从 `portal.parsers` 导入并暴露这些属性，因此这里拿到的仍是同一对象，避免无意义改写。
- 新增从 `portal.parsers` 导入：
  ```python
  from jingdezhen_air.portal.parsers import (
      ALL_AREAS,
      CITY_SET,
      DailyChartError,
      _find_dust_column,
      find_report_column_index,
      find_report_header_row,
      normalize_text,
      parse_city_daily,
      parse_dust_accumulation,
      parse_flagged_number,
  )
  ```
- 删除原定义：`DailyChartError`、`normalize_text`、`parse_flagged_number`、`_filled_parent_headers`、`_find_dust_column`、`parse_dust_accumulation`、`parse_city_daily`、`CITY_SET`/`ALL_AREAS` 两行赋值、两个 `find_report_*` partial 定义；删除不再使用的 `from functools import partial` 与 `typing` 中的 `Iterable`（`defaultdict` 仍被小时质控使用，保留）。
- `parse_dust_accumulation` 的调用点（`prepare_daily_materials`、`load_daily_materials`、`_assemble_daily_payload` 等）仍引用本模块全局名，`test_daily_charts.py` L1233/L1399/L1473/L1514/L1544 的 `patch.object(daily_charts_module, "parse_dust_accumulation", ...)` 继续拦截；`test_daily_charts.py` L26 与 L2191 取的 `_find_dust_column` 由重新导出提供。
- `tests/test_daily_local_reuse.py` L1415/L1489 取的 `daily_charts.CITY_SET`、L1432 取的 `daily_charts.ALL_AREAS` 由重新导出提供。
- **patch 桥接**（仅 `read_xls_matrix` 一个名字）：由于 `tests/test_batch6_shared_rules.py` L55/L58 patch `daily_charts.read_xls_matrix` 后调用 `parse_city_daily`，且 `tests/test_weekly_charts.py` L1868 patch `generate_daily_charts.read_xls_matrix` 后经 `check_weekly_materials`/`_load_current_city_daily` 间接触发 `parse_city_daily`，而搬迁后解析函数的全局命名空间在 `portal.parsers`，需要在 `daily_charts.py` 顶部导入区之后加一个明确的模块类钩子，把对 `daily_charts.read_xls_matrix` 的赋值同步给 `portal.parsers.read_xls_matrix`：
  ```python
  import types as _types
  import jingdezhen_air.portal.parsers as _portal_parsers

  class _ParserPatchBridge(_types.ModuleType):
      """把单测对旧模块 read_xls_matrix 的 patch 同步到 portal.parsers。"""
      def __setattr__(self, name: str, value: object) -> None:
          """仅当改写 read_xls_matrix 时同步解析器模块，其余属性照常写入。"""
          if name == "read_xls_matrix":
              setattr(_portal_parsers, "read_xls_matrix", value)
          super().__setattr__(name, value)

  sys.modules[__name__].__class__ = _ParserPatchBridge
  ```
  - 该写法只在被 patch 时同步一个读表函数，`portal/parsers.py` 自身完全不知道 `workflows` 的存在，不产生反向导入；退出 `with` 时 `unittest.mock.patch` 恢复原值同样经此同步还原。
  - 类与方法都带中文 docstring，满足 `tests/test_daily_charts.py` L2158–L2170 的全模块 AST 文档检查；方法内无嵌套函数，不影响 L2172–L2188 的嵌套函数检查。

### 3.4 下游引用不变清单

- `workflows/weekly_charts.py` L57–L81 从 `briefing`、`daily_charts` 导入的 `CITY_NAMES`、`parse_exported_date`、`DailyChartError`、`normalize_text`、`parse_city_daily`、`parse_flagged_number`，搬迁后仍是两个 workflow 模块的同名属性，且与 `portal.parsers` 中的定义是同一对象。
- `forecast_system.py` L59、L1360–L1367 的导入不变；根目录 `generate_briefing.py`、`generate_daily_charts.py` 薄入口不改。
- 公开函数签名与返回类型不变，`generate_weekly_charts.parse_city_daily` 等旧导入路径继续可用。

## 四、`mock.patch` 路径核对结论

| 测试位置 | patch 目标 | 搬迁后是否生效 | 说明 |
| :--- | :--- | :--- | :--- |
| `test_briefing.py` L117 | `generate_briefing.read_county_summaries` | 生效 | `run()` 在 `briefing` 模块全局查名字，patch 替换该模块属性即可 |
| `test_daily_charts.py` L1233/L1399/L1473/L1514/L1544 | `daily_charts_module.parse_dust_accumulation` | 生效 | 调用点都在 `daily_charts` 模块内的其余函数 |
| `test_weekly_charts.py` L787 等 | `generate_weekly_charts.parse_city_daily`、`weekly_charts.parse_city_daily` | 生效 | 调用点在 `weekly_charts` 模块内，与定义位置无关 |
| `test_batch6_shared_rules.py` L55/L58 | `daily_charts.read_xls_matrix` 后调 `parse_city_daily` | 需要桥接才生效 | 解析函数全局命名空间已变为 `portal.parsers`；由 3.3 桥接同步 |
| `test_weekly_charts.py` L1868 | `generate_daily_charts.read_xls_matrix` 后间接调 `parse_city_daily` | 需要桥接才生效 | 同上，同一桥接覆盖 |
| `test_daily_charts.py` L226/L248/L275/L301/L546/L617/L670/L1604/L1619/L1628/L1682 | `generate_daily_charts.read_xls_matrix` 后调 `parse_hourly`、`parse_partial_hourly_for_forecast`、`assess_city_daily_with_station_hours` | 生效 | 被调函数仍留在 `daily_charts` 模块，不受搬迁影响 |
| `test_daily_charts.py` L2158–L2188 | 扫描 `daily_charts.py` 源码的文档与嵌套函数 | 生效 | 桥接类/方法补中文 docstring；无新增嵌套函数 |
| 其他测试 | `load_workbook`、`from_excel`、`parse_number`、`parse_exported_date`、`normalize_text`、`parse_flagged_number`、`CITY_NAMES`、`BriefingError`、`DailyChartError`、`Observation`、`CountySummary` 等 | 无 patch 命中 | 全仓 `tests/` 检索确认没有对上述依赖名字的 patch |

## 五、过程文件、行为与预期行数

- 磁盘过程文件：0 新增、0 删除、0 改名；不读写任何业务数据文件。
- 业务行为：4 个函数只换定义模块与补齐中文文档/步骤注释，解析规则、异常类型、报错文字、返回字段与顺序完全一致；导入清理只删掉已无引用的 `math`、`load_workbook`、`from_excel`、`partial`、`Iterable`。
- 预期变动：

| 文件 | 改前行数 | 预计改后行数 | 变动性质 |
| :--- | :---: | :---: | :--- |
| `jingdezhen_air/portal/parsers.py` | 11 | 约 330–370 | 写入 4 个解析函数及全部公共依赖，替换原两行反向导入 |
| `jingdezhen_air/workflows/briefing.py` | 1183 | 约 1060–1075 | 删定义、改导入、删 3 个无用导入 |
| `jingdezhen_air/workflows/daily_charts.py` | 3230 | 约 3070–3095 | 删定义、改导入、加 `read_xls_matrix` patch 桥接 |
| `docs/V2-08_portal_parsers_详细设计.md` | 新增 | 约 200 | 本设计稿 |

- 不动文件：`tests/` 全部、根目录 4 个兼容入口、`workflows/weekly_charts.py`、`common/excel_io.py`、`portal/client.py`、`portal/access_lock.py`、其余 `jingdezhen_air/` 文件。

## 六、验收命令（全部在 `jingdezhen_briefing_refactor/` 下执行）

1. 开工前只读复核：`git branch --show-current` 输出 `v2-project`；`git rev-parse --short HEAD` 输出 `060be20`；3 个目标文件 SHA-256 与第一节一致；不一致立即停止。
2. 施工后主验收（显式设哈希种子）：
   - PowerShell：`$env:PYTHONHASHSEED='0'; .\.venv\Scripts\python.exe -m unittest tests.test_v2_config tests.test_v2_portal tests.test_v2_storage tests.test_v2_workflows tests.test_data_ledgers tests.test_batch6_shared_rules tests.test_briefing tests.test_daily_charts`
   - 补充回归（覆盖 patch 桥接与旧导出属性，建议一并执行）：同上命令追加 `tests.test_weekly_charts tests.test_daily_local_reuse`。
3. 静态与反向导入检查：
   - `git grep -n "from jingdezhen_air.workflows" jingdezhen_air/portal/parsers.py` 必须无输出；
   - `git grep -n "workflows" jingdezhen_air/portal/parsers.py` 必须无输出；
   - `git diff --check jingdezhen_air` 退出码为 0。
4. 同一对象身份核对（由 `tests.test_v2_portal` 的 `assertIs` 覆盖）：`parsers.parse_city_daily is generate_daily_charts.parse_city_daily`、`parsers.parse_dust_accumulation is generate_daily_charts.parse_dust_accumulation`、`parsers.read_county_summaries is generate_briefing.read_county_summaries`、`parsers.read_baseline_records is generate_briefing.read_baseline_records`。
5. 回执必须列出：修改/新增文件清单与各自行数变化、`portal/parsers.py` 循环导入/反向导入检查结果、完整测试输出（通过数/失败数/耗时）、`git diff --check jingdezhen_air` 结果；若 `tests.test_batch6_shared_rules` 的跨进程用例偶发超时，单独复跑 3 次核实是否并发偶发，并在回执注明。
6. 停止条件：任一基线哈希不符、任一验收测试出现非已知偶发失败、静态检查出现任何匹配、或 `git diff --check` 非 0，立即停止并如实报告，不得改动测试或绕过检查。
