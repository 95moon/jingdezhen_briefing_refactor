# V2-09 详细设计：平台页面校验与报表下载迁入 `jingdezhen_air/portal/downloads.py`

## 一、基线与阶段边界

- 仓库：`jingdezhen_briefing_refactor/`；分支 `v2-project`；HEAD `85d0169`（只读核对 `git branch --show-current`、`git rev-parse --short HEAD`）。
- 本阶段只做只读摸底与设计稿，严禁修改业务源码、`tests/` 与执行任何 Git 写操作；唯一新增文件为本设计稿。

| 目标文件 | 当前行数 | SHA-256 | 前缀核对 |
| :--- | :---: | :--- | :---: |
| `jingdezhen_air/portal/client.py` | 160 | `baa81cd3776257b87df79053efefbaec5923cf591ddaa7944de439c8392d390f` | BAA81CD3，一致 |
| `jingdezhen_air/workflows/briefing.py` | 1057 | `0bd305f3d9787d7e7607a5684e937b423483207cd507fbd80f9d546e13b95953` | 0BD305F3，一致 |
| `jingdezhen_air/workflows/daily_charts.py` | 3072 | `76e16bba8cecf794fcc6f0af552637f9218cac68ad82b959aaa95c4d7076b06b` | 76E16BBA，一致 |

- 目标：把 Playwright 页面校验、城市/区县下载、空气报表查询导出整块代码迁入 `portal/downloads.py`；`portal/client.py` 改为直接调用 `portal/downloads.py`，不再延迟导入 `generate_briefing` / `generate_daily_charts`；顺手把 `client.py` L119 注释末尾多余的 `o` 去掉。
- 推荐方案：**新建单个 `jingdezhen_air/portal/downloads.py`**（约 1150 行），不拆成两个文件。拆分需要把 URL 常量、页面步骤、入口函数分到两个 portal 模块并处理互相引用与两套 patch 转发，收益小于复杂度。

## 二、搬迁符号精确行号

### 2.1 `workflows/briefing.py`（5 个函数 + 8 个常量）

| 符号 | 改前行号 | 行数 | 说明 |
| :--- | :--- | :---: | :--- |
| `validate_portal_page` | L198–L214 | 17 | 核对平台页面 URL、HTTP 状态与必需控件 |
| `validate_export_url` | L217–L241 | 25 | 核对城市导出地址日期、审核状态、站点编码 |
| `download_city_daily_data` | 装饰器 L246，定义 L247–L377 | 132 | `@platform_locked(AIR_PLATFORM)`，下载城市日均表并写 `national_stations.json` |
| `validate_county_export_url` | L381–L401 | 21 | 核对区县导出地址日期与站点编码 |
| `download_county_daily_data` | 装饰器 L404，定义 L405–L606 | 202 | `@platform_locked(AIR_PLATFORM)`，下载四区县日均表并写 `county_stations.json` |
| `ROOT_URL` / `DAILY_URL` / `COUNTY_URL` | L62 / L63 / L64 | 各 1 | 平台地址常量 |
| `SELECTOR_URL` / `COUNTY_SELECTOR_URL` | L65–L68 / L69–L72 | 4 / 4 | 两个站点选择器地址 |
| `EXPECTED_COUNTY_NATIONAL_STATION_COUNT` / `EXPECTED_COUNTY_PROVINCIAL_STATION_COUNT` | L80 / L81 | 各 1 | 区县下载期望的国控、省控站数量（均为 4） |
| `TARGET_CITY_CODE` | L85 | 1 | 区县站点清单日志使用的 `"360200"` |

### 2.2 `workflows/daily_charts.py`（`previous_year_date` + 整段 D03 平台报表代码 L399–L1056）

| 符号 | 改前行号 | 行数 | 符号 | 改前行号 | 行数 |
| :--- | :--- | :---: | :--- | :--- | :---: |
| `previous_year_date` | L284–L291 | 8 | `_verify_query_fields` | L769–L798 | 30 |
| `_visible_locator` | L399–L409 | 11 | `_submit_report_query` | L801–L813 | 13 |
| `_click_with_force_fallback` | L413–L419 | 7 | `_save_exported_report` | L816–L892 | 77 |
| `_click_first_text` | L422–L445 | 24 | `_validate_exported_file` | L895–L905 | 11 |
| `_report_scopes` | L448–L450 | 3 | `_query_and_export` | L909–L931 | 23 |
| `_find_report_scope` | L453–L493 | 41 | `_open_authenticated_context` | L934–L941 | 8 |
| `_click_comparison_report_tab` | L496–L585 | 90 | `_open_report_from_navigation` | L944–L972 | 29 |
| `_select_hourly_tab` | L588–L606 | 19 | `_open_report_page` | L975–L1002 | 28 |
| `_select_daily_tab` | L609–L631 | 23 | `_save_failure_diagnostics` | L1005–L1015 | 11 |
| `_set_hidden` | L634–L644 | 11 | `download_text_report` | 装饰器 L1020，定义 L1021–L1056 | 36 |
| `_wait_for_report_idle` | L647–L678 | 32 | `_ReportQueryValues` | L703–L713 | 11 |
| `_set_station_fields` | L681–L700 | 20 | `_fill_query_fields` | L716–L766 | 51 |

- 搬迁范围为 `# ── [D03] 平台报表 ──`（L398）到 `download_text_report` 返回语句结束（L1056），中间 23 个函数/类原样搬运，仅补中文文档与步骤注释，不改逻辑与异常文案。

## 三、内部依赖与处理表

| 依赖 | 原定义/来源 | 被哪些搬迁函数使用 | 处理方式 |
| :--- | :--- | :--- | :--- |
| `BriefingError` | `portal/parsers.py` L30 | 5 个简报侧搬迁函数 | 从 `portal.parsers` 导入，不重复定义，异常类型仍是同一对象 |
| `DailyChartError` | `portal/parsers.py` L34 | daily 侧全部搬迁函数 | 从 `portal.parsers` 导入 |
| `AIR_PLATFORM` / `platform_locked` | `portal/access_lock.py` L26 / L233 | 3 个下载入口函数 | 从 `portal.access_lock` 导入；`platform_locked` 运行时在模块全局查 `platform_access`，测试 patch `platform_access_lock.platform_access` 继续生效 |
| `ROOT_URL`、`DAILY_URL`、`COUNTY_URL`、`SELECTOR_URL`、`COUNTY_SELECTOR_URL` | `briefing.py` L62–L72 | 城市/区县下载 | 移入 `portal/downloads.py`；`briefing.py` 重新导入保留旧属性（`weekly_charts.py` 仍从 briefing 取 `COUNTY_SELECTOR_URL`） |
| `EXPECTED_COUNTY_NATIONAL_STATION_COUNT`、`EXPECTED_COUNTY_PROVINCIAL_STATION_COUNT` | `briefing.py` L80–L81 | 区县下载 | 移入 `portal/downloads.py`；`briefing.py` 重新导入保留旧属性 |
| `TARGET_CITY_CODE` | `briefing.py` L85 | 区县下载 | 移入 `portal/downloads.py`；`briefing.py` 重新导入（自身计算仍在用） |
| `EXPECTED_NATIONAL_STATION_COUNT` | `briefing.py` L79 | 不搬迁 | 留在 `briefing.py`（`parse_args` 与 `forecast_system.py` 仍用） |
| `previous_year_date` | `daily_charts.py` L284–L291 | `_fill_query_fields` | 移入 `portal/downloads.py`；`daily_charts.py` 从 downloads 重新导入（`_DailyDates` L343/L348 仍在用） |
| 标准库 `json`、`re`、`urllib.parse`（`parse_qs` / `unquote` / `urljoin` / `urlparse`） | 两个 workflow 顶部 | 简报侧下载函数 | `portal/downloads.py` 自己导入；`briefing.py` 删除搬迁后不再使用的 `re` 与 `urllib.parse` 导入，保留 `json` |
| 标准库 `time as time_module`、`dataclass`、`Any`、`Sequence`、`Path`、`date` | 两个 workflow 顶部 | daily 侧查询导出步骤 | `portal/downloads.py` 自己导入；`daily_charts.py` 保留 `time_module` 名称（测试 patch `time_module.monotonic` 需要属性存在；stdlib 模块对象共享，patch 自动作用于 downloads） |
| Playwright：`sync_playwright`、`PlaywrightError`、`Frame`、`Locator`、`Page`、`PlaywrightTimeoutError` | 两文件顶部 | 浏览器启动、控件定位、等待 | `portal/downloads.py` 自己导入；`daily_charts.py` 保留 `sync_playwright` 属性作为旧测试 patch 目标，保留 `PlaywrightTimeoutError` 供 `main()` 异常捕获；`briefing.py` 保留 `PlaywrightTimeoutError` 供 `main()`，删除不再使用的 `sync_playwright` |
| `portal/client.py` 依赖 | 原先方法内延迟导入根目录 `generate_*` | 3 个转发方法 | 改为导入同层 `from jingdezhen_air.portal import downloads`，并始终以 `downloads.download_text_report(...)` / `downloads.download_city_daily_data(...)` / `downloads.download_county_daily_data(...)` 形式在调用时取模块属性，确保 patch `downloads` 模块属性对客户端生效 |

- `portal/downloads.py` 允许的导入只有：标准库、Playwright，以及 `jingdezhen_air.portal.parsers`、`jingdezhen_air.portal.access_lock`；不导入 `jingdezhen_air.workflows.*`、根目录 `generate_*`、`config`、`common`、`storage`、`portal.client`。

## 四、依赖方向（改前 vs 改后）

改前：
```text
workflows/briefing.py        ← 定义 validate_portal_page / download_city_daily_data / download_county_daily_data 等
workflows/daily_charts.py    → workflows/briefing.py（URL 常量、download_city_daily_data、BriefingError 等）
workflows/weekly_charts.py   → workflows/briefing.py（validate_portal_page、download_city_daily_data、COUNTY_SELECTOR_URL）
                             → workflows/daily_charts.py（download_text_report 等）
portal/client.py             →（方法内延迟 import）generate_daily_charts / generate_briefing（根转发入口 → workflows）
```

改后：
```text
portal/downloads.py          → 标准库 / Playwright / portal.parsers / portal.access_lock
portal/client.py             → portal.downloads（调用 downloads.xxx 模块属性；不再出现 generate_*）
workflows/briefing.py        → portal.downloads（重新导出搬迁函数与常量，保留旧模块属性）
workflows/daily_charts.py    → portal.downloads（重新导出搬迁函数与私有步骤，保留旧模块属性）
workflows/weekly_charts.py   → 不改，继续从 briefing/daily_charts 取同名重导出对象
```

- 预期行数变化：`portal/downloads.py` 新增约 1150 行；`portal/client.py` 160 → 约 158 行（删 3 处延迟导入、加 1 处 downloads 导入、改 3 处调用前缀，L119 去掉末尾 `o`）；`workflows/briefing.py` 1057 → 约 670 行；`workflows/daily_charts.py` 3072 → 约 2460 行（均含后文方案 A 的桥接代码，方案 B 略少约 15～20 行）。
- 不改文件：`tests/`（方案 A）、根目录 4 个兼容入口、`workflows/weekly_charts.py`、`portal/parsers.py`、`portal/access_lock.py`、`common/`、`config/`、`storage/`。

## 五、测试 `mock.patch` 影响清单与 A/B 对比

### 5.1 全部命中点

| 测试位置 | 当前 patch 目标 | 搬迁后直接结果 | 处理 |
| :--- | :--- | :--- | :--- |
| `test_v2_portal.py` L21–L22 | `generate_daily_charts.download_text_report` 后调 `client.download_text_report` | 客户端改调 `downloads` 后拦截不到 | 方案 A 桥接转发；方案 B 改 patch 目标为 `downloads` |
| `test_v2_portal.py` L48–L52 | `generate_briefing.download_city_daily_data` 后调 `client.download_city_daily` | 同上 | 同上 |
| `test_v2_portal.py` L70 | `generate_briefing.download_county_daily_data` 后调 `client.download_county_daily` | 同上 | 同上 |
| `test_briefing.py` L89–L90 | `generate_briefing.download_city_daily_data` / `download_county_daily_data` 后调 `run_briefing` | 调用点在 `briefing.run()` 模块全局，重导出后直接生效 | 无需桥接也通过 |
| `test_daily_charts.py` L1812–L1816 | `daily_charts_module._fill_query_fields`、`_verify_query_fields`、`_submit_report_query`、`_save_exported_report`、`_validate_exported_file` 后调 `_query_and_export` | 被调函数在 downloads 全局查步骤，patch 工作流属性拦截不到 | 需桥接转发到 `downloads` |
| `test_daily_charts.py` L1931–L1933、L1959–L1961、L1977–L1979 | `daily_charts_module._click_with_force_fallback` 后调 `_save_exported_report` | 同上 | 需桥接转发 |
| `test_daily_charts.py` L2007–L2008、L2020–L2021 | `daily_charts_module._open_authenticated_context` 后调 `download_text_report` | 同上 | 需桥接转发 |
| `test_daily_charts.py` L2041–L2042、L2054–L2055、L2068 | `daily_charts_module._open_report_from_navigation`、`_find_report_scope` 后调 `_open_report_page` | 同上 | 需桥接转发 |
| `test_daily_charts.py` L2091–L2097 | `daily_charts_module._open_authenticated_context`、`_open_report_page`、`_query_and_export` 后调 `download_text_report` | 同上 | 需桥接转发 |
| `test_batch8_reliability.py` L72 | `daily._wait_for_report_idle`、`_set_hidden` 后调 `_query_and_export` | 同上 | 需桥接转发 |
| `test_batch8_reliability.py` L89/L98、`test_daily_charts.py` L1979 | `daily_charts_module.time_module.monotonic` | 两模块引用同一个 stdlib `time` 模块对象 | 无需桥接，保留 `time_module` 属性即可 |
| `test_daily_charts.py` L130、`test_daily_local_reuse.py` L1677 | `generate_daily_charts.sync_playwright` | 旧模块必须保留该属性，否则 patch 报 AttributeError；对应场景未调用搬迁下载函数 | 保留 `sync_playwright` 名称，桥接可一并同步 |
| `test_daily_charts.py` L1128、L1292、`test_daily_local_reuse.py` L1334–L1335、L1670–L1674 | 工作流模块上的 `download_text_report` / `download_city_daily_data` | 调用点仍在 workflow 模块内（如 `_acquire_dust_reference_report` L2425），重导出后 patch 直接生效 | 无需桥接也通过 |
| `test_weekly_charts.py` L166–L170、L702–L705、L3978 等 | `generate_weekly_charts` / `weekly_charts` 的 `download_city_daily_data`、`download_text_report`、`sync_playwright` | weekly 模块自身调用点查 weekly 全局，重导出后生效；weekly 不改 | 无需改动 |
| `test_daily_charts.py` L2007/2020/2090、`test_weekly_charts.py` L170 | `platform_access_lock.platform_access` | 根入口 `platform_access_lock.py` 是 `portal.access_lock` 模块别名，patch 改写同一模块对象；装饰器调用时查该模块全局 | 无需改动 |

### 5.2 方案 A：不改 `tests/` 的纯兼容做法（推荐）

- `portal/client.py` 改为 `from jingdezhen_air.portal import downloads` 并在方法内以 `downloads.xxx(...)` 调用，消除根模块反向导入。
- `workflows/briefing.py` 增加模块类桥接（与 V2-08 的 `_ParserPatchBridge` 同思路），把旧模块上 5 个公开搬迁函数的属性赋值同步到 `portal.downloads`：`validate_portal_page`、`validate_export_url`、`download_city_daily_data`、`validate_county_export_url`、`download_county_daily_data`。
- `workflows/daily_charts.py` 扩展现有模块类桥接：保留 `read_xls_matrix → portal.parsers` 同步，同时把 `portal.downloads` 中与旧模块同名的全部重新导出符号（23 个搬迁函数/类 + `previous_year_date` + `download_text_report` + `sync_playwright`）的赋值同步到 `portal.downloads`；`time_module` 走共享 stdlib 模块对象，无需转发。
- 其余 `workflows` 重新导出全部搬迁名称，保证 `from generate_daily_charts import _ReportQueryValues / _fill_query_fields / ...`、`inspect.signature`、属性直接访问与旧 patch 路径全部不变。
- 代价：约 25 个名字纳入转发表，两个模块各需一个 `types.ModuleType` 子类与中文 docstring，合计新增约 35～45 行兼容代码；模块类魔法对初学者不直观，且测试仍走旧 patch 路径而非直接验证 `portal.downloads`；后续测试切换后可一并删除。收益：`tests/` 零改动，全部旧测试（含 D04 私有步骤用例）预期原样通过。

### 5.3 方案 B：最小同步修改 `tests/test_v2_portal.py` 的 patch 目标

- 改 `tests/test_v2_portal.py` 约 5 行：新增 `from jingdezhen_air.portal import downloads`，把 L21–L22 改为 `patch.object(downloads, "download_text_report", return_value=Path("out.xls"))`，L48–L52 改为 `patch.object(downloads, "download_city_daily_data", ...)`，L70 改为 `patch.object(downloads, "download_county_daily_data")`。
- 其余旧测试并非全部不受影响：`test_daily_charts.py` D04-2/D04-5/D04-6/D04-7/D04-8 共约 16 处 `patch.object(daily_charts_module, ...)` 与 `test_batch8_reliability.py` L72 的 2 个 patch 仍指向搬迁后的私有步骤函数；若不保留 `daily_charts` 桥接，这些测试会失败。要彻底去掉桥接，必须同步改这两个测试文件约 20 行 patch 目标，已超出“仅改 test_v2_portal.py”的范围。
- 因此方案 B 单独采用时仍需保留 `daily_charts` 的私有步骤桥接（只省掉 briefing 桥接与 1～2 个名字），效果是混合了“客户端新 patch 路径 + 旧测试 patch 路径”两套约定，收益有限。

**推荐结论**：采用方案 A，保持旧测试零改动并延续 V2-08 的桥接兼容策略；如用户希望减少桥接，可在本批同时授权修改 `test_v2_portal.py`、`test_daily_charts.py`、`test_batch8_reliability.py` 三处 patch 目标（约 25 行），再完全删除桥接。

## 六、验收方案

1. 开工前：`git branch --show-current` 为 `v2-project`；`git rev-parse --short HEAD` 为 `85d0169`；3 个目标文件 SHA-256 与第一节一致；不一致立即停止。
2. 反向导入静态检查（均必须无输出）：
   - `git grep -n "from jingdezhen_air.workflows" jingdezhen_air/portal/`
   - `git grep -n "generate_briefing\|generate_daily_charts" jingdezhen_air/portal/`
   - `git grep -n "workflows" jingdezhen_air/portal/downloads.py jingdezhen_air/portal/client.py`
   - 说明：`portal/downloads.py` 的注释与文档字符串中也不要出现 `workflows`、`generate_briefing`、`generate_daily_charts` 字样，避免 grep 误命中。
3. 排版检查：`git diff --check jingdezhen_air` 退出码 `0`。
4. 主验收测试（显式 `PYTHONHASHSEED=0`，使用 `.venv/Scripts/python.exe`）：
   - `tests.test_v2_config tests.test_v2_portal tests.test_v2_storage tests.test_v2_workflows tests.test_data_ledgers tests.test_batch6_shared_rules tests.test_briefing tests.test_daily_charts tests.test_batch8_reliability tests.test_platform_access_lock`
   - 补充回归：`tests.test_weekly_charts tests.test_daily_local_reuse`（当前基线存在本机缺失 `每周图表归档` 样本与旧兼容入口源码断言导致的既有失败；记录失败清单与改前对比，不得新增本次相关失败）。
5. 额外核对：`tests.test_v2_portal` 4 项通过；`PortalClient` 三个方法调用轨迹冒烟核对；`test_daily_charts` D05-2 源码文档检查通过（桥接类与方法必须写中文 docstring，不出现禁用词、省略号占位）。
6. 停止条件：任一基线不符、反向导入 grep 出现任意输出、`git diff --check` 非 0、主验收任一模块出现失败或错误（排除既有环境缺失样本类失败并在回执逐项列出）、不得修改 `tests/`（方案 A）或超出确认的测试改动范围。

## 七、需要用户确认的决策点

1. **方案选择**：推荐方案 A（不改 `tests/`，用两个模块类桥接保留旧 patch 路径）；若选 B，请确认是否同时授权修改 `test_daily_charts.py`、`test_batch8_reliability.py` 的私有步骤 patch 目标以彻底删除 `daily_charts` 桥接。
2. **模块拆分**：推荐单文件 `portal/downloads.py`（约 1150 行），不拆 `page_actions.py` + `downloads.py`；确认是否接受单文件规模。
3. **公共常量与日期函数归属**：确认把 URL 常量、区县站点数、`TARGET_CITY_CODE` 与 `previous_year_date` 一并放入 `portal/downloads.py`，并在 `briefing.py` / `daily_charts.py` 重新导入以保留原模块属性。
4. **旧 patch 桥接命名与范围**：确认沿用/扩展 `_ParserPatchBridge` 为工作流模块统一桥接（转发 `read_xls_matrix`、搬迁函数与私有步骤名称，类 docstring 注明临时兼容、测试切换后可移除）。
5. **`portal/client.py` 调用方式**：确认顶层 `from jingdezhen_air.portal import downloads` 并在方法内调用 `downloads.xxx(...)`（保持 patch 可见性），以及顺手删除 L119 注释末尾 `o`。
