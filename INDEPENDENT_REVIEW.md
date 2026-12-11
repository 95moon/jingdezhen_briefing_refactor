# `jingdezhen_briefing_refactor` 开发规范与源码导航体系独立技术审查报告

> **审查对象**：Neon 产出的 4 份成果（开发规范、全项目审查报告、源码导航地图、AST 分析工具）  
> **对照基准**：项目真实源码与单元测试（`E:\Codex\2026-07-11\chatgpt-conversation-6a5202e1-78d0-83ec-bcce-2\outputs\jingdezhen_briefing_refactor`）  
> **执行约束**：全程只读审查；未修改任何业务源码与测试；未修订 Neon 原交付物；未操作 Git 提交；完整保留 `download_center.py` 与 `tests/test_download_center.py` 中未提交的日期传递修复。

---

## 一、总体审查结论

**结论：有条件通过（需局部修订后采纳）。**

Neon 的四份成果整体完成度较高，并非流于表面的空泛总结——绝大多数点名行号、模块分层、跨模块调用问题与测试 Mock 风险都经过了真实源码核查，尤其是**克制不盲目重命名老接口（第三梯队）**与**主动披露未读代码段和跨语言盲区**的做法非常专业。

但在独立复核真实源码与运行 AST 分析工具后，发现 **4 项需要明确修正的实质偏差**：

1. **函数总数与嵌套函数存在确定漏报（`734` vs 实测 `748`）**：`tools/generate_function_map.py` 的 `collect_defs()` 未递归进入 `If`/`Try`/`For` 语句块，导致 **14 个嵌套函数**（含 `generate_weekly_charts.py::download_payload` 内的 7 个关键下载与校验闭包）被遗漏，进而导致 `FUNCTION_MAP.md` 与 `full_project_function_audit.md` 中的“734 函数、零遗漏”结论不准确。
2. **日期参数规范错误合并了不同业务口径**：`python_function_design_standard.md` 将 `cutoff` 与 `run_day` 归入“通常为 `report_date - 1 天`”的 `target_date` 并禁用，但源码中 `generate_weekly_charts.py` 的 `cutoff` 是**上周日截断日**、`forecast_system.py` 的 `run_day` 是**当日实时小时采样日**（晚间为 `publication - 1`，次晨为 `publication` 本身），强行合并会破坏业务语义。
3. **高优先级缺陷误判与漏排并存**：
   - **误判**：将 `daily_briefing_lite.py:108` 未传 `--date` 列为第一梯队修复项 **A5**（与 `download_center.py` 原漏传 `--report-date` 类比），但源码 `generate_daily_charts.py:3583` 在传入 `--report-date` 时默认 `target_date = publication_date - 1`，该处**并非功能缺陷**。
   - **漏排**：报告第 3.7 节已发现 `official_report_cache.py:145,268` 只捕获 `(OSError, OfficialReportCacheError, ValueError)`，而 `generate_weekly_charts.py:1904,2042` 与 `daily_official_validators.py:179` 传入的校验器会抛出 `WeeklyChartError` / `DailyChartError`（均继承自 `RuntimeError`），导致缓存/历史候选失效时**直接崩溃而非回退**；这一真实潜在缺陷却未列入改进梯队。
   - **缺漏**：**A4** 只点名 `login_portal.py:716` 将 `@platform_locked` 挂在 `main()`，却遗漏了同样把 `@platform_locked` 挂在 `main()` 的 `noise_download.py:997`、`noise_login.py:233` 与 `download_noise_rate_samples.py:57`。
4. **AST 工具存在多类误报与静态过度推断风险**：`tools/generate_function_map.py` 存在 `subproc_targets` 匹配任意 `.py` 字符串、`FILE_IO_CALLS` 将 `os.environ.copy()` 误判为文件 I/O、`scan_test_references` 按裸标识符匹配将无关测试挂到同名函数（如 `error`、`text`、`parse_args`）等明显误报；且将约 900 行机械索引直接塞入 `FUNCTION_MAP.md`，对以数据分析为主、缺少系统开发经验的学习者而言信息过载。

---

## 二、四项成果的独立评价

| 成果 | 定位与亮点 | 主要不足 | 综合评级 |
| :--- | :--- | :--- | :---: |
| [python_function_design_standard.md](file:///C:/Users/HASEE/.gemini/antigravity/brain/d0672384-32dd-4106-8b01-bd25944b3a09/python_function_design_standard.md) | 前缀语义清晰；正确强调纯函数边界、关键字传参、`Sequence` 防耗尽、退出码与测试检索；能针对真实痛点制定约定 | 日期词表错误合并 `cutoff`/`run_day`；部分 PEP 引用把工程约定当成 PEP 要求；五层模型未准确反映 L4 调 Node `.mjs` 与预测子域独立性；部分规范若回溯套用偏重 | **B+**（需修订日期口径与边界） |
| [full_project_function_audit.md](file:///C:/Users/HASEE/.gemini/antigravity/brain/d0672384-32dd-4106-8b01-bd25944b3a09/full_project_function_audit.md) | 29 模块通读 + 3 大模块抽样诚实透明；准确识别多个名实不符、跨模块私有导入与 `Iterable` 隐患；第三梯队保留策略务实 | 沿用 AST 漏报后的 `734` 口径（实为 `748`）；**A5** 误判为缺陷；遗漏 `official_report_cache` 异常回退故障及噪声模块同款 `@platform_locked` 错位；部分纯风格美化（A6）排入第一梯队 | **B+**（核心事实扎实，优先级与个案定性需校准） |
| [FUNCTION_MAP.md](file:///E:/Codex/2026-07-11/chatgpt-conversation-6a5202e1-78d0-83ec-bcce-2/outputs/jingdezhen_briefing_refactor/FUNCTION_MAP.md) | 第 1–4 节极具导航价值：明确区分 `import`、子进程、线程回调、高阶回调与 `@platform_locked`，并单独列出静态分析盲区与测试 Monkey-Patch 风险 | 全文 1,228 行，第 5 节占 ~900 行机械表格且漏 14 个嵌套函数；跨模块 Mermaid 图把 L3 校验/策略模块画入 L4 框且缺 6 个生产模块；流程图省略个别关键分支 | **B**（1–4 节优秀，需拆分第 5 节并修图） |
| [tools/generate_function_map.py](file:///E:/Codex/2026-07-11/chatgpt-conversation-6a5202e1-78d0-83ec-bcce-2/outputs/jingdezhen_briefing_refactor/tools/generate_function_map.py) | 严格只读静态 AST 分析，不执行业务代码、不修改源码；命令行与 JSON/Markdown 输出接口清晰 | `collect_defs` 漏扫条件/异常处理块内 14 个函数；`copy` 误报文件 I/O、路径检查误报子进程、裸 token 匹配误报测试引用；相对导入与包导入处理脆弱；607 行中包含过多低精度启发式推断 | **C+**（安全可用，但静态解析精度需修正并瘦身） |

---

## 三、各维度详细审查与源码证据

### （一）开发规范审查（`python_function_design_standard.md`）

#### 1. 官方规范、业界惯例与项目自定义约定的区分
- **准确之处**：PEP 8（`snake_case`、`_helper`）、PEP 585/604（`dict[str, list[str]]`、`Path | None`）、Google Style 动词开头与避免可变默认参数、项目专属的台账对称契约均归类清晰。
- **需修正之处**：
  - 规范第 14 行将“多同类型参数用 `*` 强制仅限关键字传参”标注为 **PEP 3102**。PEP 3102 仅定义了 `*` 语法，而“同类型参数 ≥ 2 或总参数 ≥ 4 时必须加 `*`”属于**工程约定/项目规范**，并非官方语法要求。
  - 规范第 12 行要求“公开函数写祈使句 docstring（PEP 257）”。在本项目中文/双语业务代码（如 [generate_daily_charts.py:1122](file:///E:/Codex/2026-07-11/chatgpt-conversation-6a5202e1-78d0-83ec-bcce-2/outputs/jingdezhen_briefing_refactor/generate_daily_charts.py#L1122)、[forecast_system.py:223](file:///E:/Codex/2026-07-11/chatgpt-conversation-6a5202e1-78d0-83ec-bcce-2/outputs/jingdezhen_briefing_refactor/forecast_system.py#L223)）中，大量函数使用清晰的中文陈述式说明，机械套用英文祈使句标准并不贴合实际。

#### 2. 函数命名前缀语义
- `parse_*` / `calculate_*` / `is_*`/`has_*`/`needs_*` 作为纯函数边界、`validate_*`（抛异常）vs `verify_*`（返 `bool`）vs `check_*`（返状态码）、`acquire_*`（缓存优先+在线兜底）均高度契合项目真实设计，且容易理解。
- **轻微过细之处**：`load_`（业务台账/配置）与 `read_`（原始行/矩阵）的区分在 `generate_briefing.py`（[read_city_records](file:///E:/Codex/2026-07-11/chatgpt-conversation-6a5202e1-78d0-83ec-bcce-2/outputs/jingdezhen_briefing_refactor/generate_briefing.py#L654) 返回 `dict[str, list[Observation]]`、[`read_county_summaries`](file:///E:/Codex/2026-07-11/chatgpt-conversation-6a5202e1-78d0-83ec-bcce-2/outputs/jingdezhen_briefing_refactor/generate_briefing.py#L785) 返回 `list[CountySummary]`）及 `forecast_system.py`（[`load_settings`](file:///E:/Codex/2026-07-11/chatgpt-conversation-6a5202e1-78d0-83ec-bcce-2/outputs/jingdezhen_briefing_refactor/forecast_system.py#L4735) 仅读 JSON）中并非严格成立，应定位为“新模块参考约定”，不应对旧模块做机械改名。

#### 3. 日期参数的业务含义核查（**关键发现：存在口径混淆**）
规范第 3.1 节的日期统一词表试图把所有“非汇报日”收口为 `target_date: date`（定义为“通常为 `report_date - 1 天`”），并禁止 `cutoff`、`run_day`、`publication`、`output_date`、`policy_date`。经对照源码，以下 **4 类真实业务日期不可合并**：

| 源码写法与位置 | 真实业务含义 | 为何不能合并进规范词表 | 严重程度 |
| :--- | :--- | :--- | :---: |
| `cutoff`（[generate_weekly_charts.py:476,1720](file:///E:/Codex/2026-07-11/chatgpt-conversation-6a5202e1-78d0-83ec-bcce-2/outputs/jingdezhen_briefing_refactor/generate_weekly_charts.py#L1720)、[noise_download.py:837](file:///E:/Codex/2026-07-11/chatgpt-conversation-6a5202e1-78d0-83ec-bcce-2/outputs/jingdezhen_briefing_refactor/noise_briefing/noise_download.py#L837)） | 周报场景下由 `last_completed_sunday(report_date)` 计算的**上周日统计截止日** | 只有周一运行时才是 `report_date - 1`；周二至周日运行时可早于 `report_date` 2~7 天。与日度 `target_date = report_date - 1` 不是同一口径 | **高** |
| `run_day`（[forecast_system.py:1244,5239,6390](file:///E:/Codex/2026-07-11/chatgpt-conversation-6a5202e1-78d0-83ec-bcce-2/outputs/jingdezhen_briefing_refactor/forecast_system.py#L6390)） | 预测中**采集当日截至某小时实时临近数据**的运行日 | 在 `run_evening` 中 `run_day = reference - 1`（今日 17 时）；在 `run_daily_release` 中 `run_day = reference`（**当日**上午 07~10 时），此时昨日核验日才是 `reference - 1`。将 `run_day` 归为 `report_date - 1` 会直接弄反次晨预测输入日期 | **高** |
| `output_date`（[generate_daily_charts.py:3584](file:///E:/Codex/2026-07-11/chatgpt-conversation-6a5202e1-78d0-83ec-bcce-2/outputs/jingdezhen_briefing_refactor/generate_daily_charts.py#L3584)） | 每日五图归档与图表抬头日期 | 常规模式下等于 `publication_date`（汇报日），但在 `--sample` 模式下**刻意等于 `target_date`**（样例自身日期），因而确实需要独立于 `report_date` 与 `target_date` 的语义 | **中** |
| `--reference-date`（[forecast_system.py:6788](file:///E:/Codex/2026-07-11/chatgpt-conversation-6a5202e1-78d0-83ec-bcce-2/outputs/jingdezhen_briefing_refactor/forecast_system.py#L6788) `hourly-weather`） | 未来三天逐小时气象表的**起始第一天** | 同模块内 `evening`/`daily`/`draft` 的 `--reference-date` 指简报发布日，唯独 `hourly-weather` 指起始日（10 时前后分别为当天/次日），规范未识别出这一模块内部歧义 | **中** |

#### 4. 五层职责模型与过度规范化评估
- **五层模型贴合度**：对空气质量简报、每日五图与每周七图主链路较为贴合；但存在两处与现实不符：
  1. **L4 反向调用跨语言工具与网络回调**：`city_daily_ledger.py:373`、`station_daily_ledger.py:206`、`station_hourly_ledger.py:96,164` 均直接通过 `subprocess.run` 调用 Node.js `.mjs` 脚本；`station_hourly_ledger.py:941`（`acquire_four_station_hourly_window`）在 L4 层内部承担目录扫描、手工表导入和 `downloader` 在线下载编排。
  2. **预测与噪声双轨未独立建模**：`forecast_system.py`（模型训练、VLM/LLM、Word XML、不可变期次台账）与 `noise_briefing/`（无 Python L4 台账层、由 `noise_menu.py` 调 `.mjs` 和 `source_noise_download.py` 直写 `SOURCE_LEDGER`）均难以硬套进同一张 5 层表。
- **反过度设计边界**：规范第 3.2 节提出“超过 6~8 个参数聚合为 `@dataclass(frozen=True)`”、第 4.2 节提出“6 段单文件内部顺序”。对数据分析背景的维护者而言，把本已全关键字传参（`*`）的接口（如 `load_ledger_only_materials`）硬拆成 17 字段配置类，反而增加跳转理解成本；6 段顺序与严格返回值分类应作为新模块指南，避免对稳定模块做无收益的形式主义改造。

---

### （二）全项目研究报告审查（`full_project_function_audit.md`）

#### 1. 统计口径与覆盖范围复核
- **文件数与顶层/方法数核实准确**：经全仓 AST 扫描实测，非测试非工具生产 `.py` 文件确为 **32 个**，顶层函数 **670 个**，类方法 **29 个**。
- **嵌套函数漏报 14 个（低估）**：实际 AST 遍历全部 `FunctionDef`/`AsyncFunctionDef` 共 **748 个**（`670` 顶层 + `29` 方法 + **`49` 嵌套**），而非报告宣称的 `734` 个（`35` 嵌套）。漏掉的 14 个全部位于函数内部的控制流语句块中，包括：
  - [generate_weekly_charts.py:1838-2046](file:///E:/Codex/2026-07-11/chatgpt-conversation-6a5202e1-78d0-83ec-bcce-2/outputs/jingdezhen_briefing_refactor/generate_weekly_charts.py#L1838-L2046) 的 **7 个内部下载/校验函数**（`download_missing_city_range`、`validate_prior_city_month`、`download_prior_city_month`、`download_missing_station_range`、`perform_download`、`validate_county_comparison_export`、`download_county_comparison`），恰在报告第 5.2 节明确未逐行深读的 `L1761–2239` 区间内；
  - [generate_daily_charts.py:1841](file:///E:/Codex/2026-07-11/chatgpt-conversation-6a5202e1-78d0-83ec-bcce-2/outputs/jingdezhen_briefing_refactor/generate_daily_charts.py#L1841) `open_report_from_navigation`（位于 `download_text_report` 的 `try:` 块）；
  - [noise_briefing/noise_download.py:304,441,448,680](file:///E:/Codex/2026-07-11/chatgpt-conversation-6a5202e1-78d0-83ec-bcce-2/outputs/jingdezhen_briefing_refactor/noise_briefing/noise_download.py#L441) 的 `month_index`、`visible_button`、`wait_until_export_enabled`、`level_and_status`；
  - [forecast_backtest.py:177](file:///E:/Codex/2026-07-11/chatgpt-conversation-6a5202e1-78d0-83ec-bcce-2/outputs/jingdezhen_briefing_refactor/forecast_backtest.py#L177) `average` 与 [forecast_system.py:1723](file:///E:/Codex/2026-07-11/chatgpt-conversation-6a5202e1-78d0-83ec-bcce-2/outputs/jingdezhen_briefing_refactor/forecast_system.py#L1723) `mean_tail`。

#### 2. 跨模块判断与高优先级改进候选（A1–A6 / B1–B7）真实性定性

以下严格区分**已确认缺陷 / 潜在运行隐患 / 代码设计问题 / 单纯风格偏好**：

| 对象 | Neon 的判断 | 独立核查结论与源码证据 | 真实定性 |
| :--- | :--- | :--- | :--- |
| **A1** `download_center.py` | 第一试点：88 行混 5 件事、闭包改字典、`main()` 重复调 `commands()`、未用 `import sys` | **事实准确**：L7 `import sys` 确未用；L223 选 `"5"` 时先算 `command_map` 后在 L103 重算；但 3 线程写 `first_results[label]` 在 CPython GIL 下无已知故障，生产 0 处 `import` | **代码设计/可读性优化**（非功能缺陷） |
| **A2** `city_daily_ledger.py:172 missing_dates` | `Iterable[str]` 在 `while` 内重复遍历导致耗尽隐患 | **事实准确且关键**：L175 `cities: Iterable[str]` 在 `while day <= end_date` 内层循环反复遍历，传入生成器会在第 1 天后静默漏判后续日期（13 处引用，完全向后兼容可修）。注：同文件 `materialize` 将 `for city in cities` 放在外层，不存在耗尽问题 | **已确认接口隐患（高价值）** |
| **A3** `generate_daily_charts.py:2794 crop_rendered_pngs` | 形参叫 `target_date` 实传 `output_date`，与统计日口径冲突 | **事实准确**：L3636 传入 `output_date`；全仓检索 `tests/test_daily_charts.py:832` 为位置传参，无关键字传参风险。补充：同文件 L2408 `new_run_directory(output_root, target_date)` 在 L3585 同样接收 `output_date`，可一并核实 | **命名误导隐患（低风险）** |
| **A4** `login_portal.py:716` & `L571` | `@platform_locked` 挂在 `main()` 导致 `--help` 也抢锁；`login_error_is_present` 0 调用 | **局部准确但漏报同类项**：`login_portal.py` 情况属实，全仓检索 `login_error_is_present` 确为 0 调用。**但未提及同类问题**：`noise_download.py:997`、`noise_login.py:233`、`download_noise_rate_samples.py:57` 均把 `@platform_locked` 挂在 `main()` 上 | **已确认并发锁位置缺陷** |
| **A5** `daily_briefing_lite.py:108` | 漏传 `--date (report_date - 1)`，与 `briefing_launcher` 及刚修好的 `download_center.py` 不一致 | **定性错误（误报）**：`daily_briefing_lite.py:112` 已传 `--report-date`；[generate_daily_charts.py:3582-3583](file:///E:/Codex/2026-07-11/chatgpt-conversation-6a5202e1-78d0-83ec-bcce-2/outputs/jingdezhen_briefing_refactor/generate_daily_charts.py#L3582-L3583) 逻辑为 `target_date = args.date or (publication_date - timedelta(days=1))`，因此**不会出错**。而 `download_center.py` 原问题恰恰相反（传了 `--date` 却漏传 `--report-date` 导致归档/政策日退回今天） | **单纯风格显式性偏好**（非缺陷） |
| **A6** `CityDailySeries` `TypeAlias` | 引入类型别名统一注解 | 纯注解可读性改善，不改变运行时行为，不应排在真实缺陷之前 | **代码可读性偏好** |
| **B1–B7** | `test_bailian_vision.py`、`load_ledger_only_materials`、`validate_station_week_file`、私有导入、命名不符、`argv` 缺失、重复实现等 | 经核查均存在真实源码依据（除 `B7` 纯改名 `commands()` 对 `test_download_center.py` 等存在测试 Mock 绑定外）。尤其 `B3` 中 `generate_weekly_charts.py:50-51` 跨模块导入私有符号 `_column_index`/`_find_header_row` 及 `validate_station_week_file -> bool` 永不返回 `False` 值得处理 | **代码设计与边界契约问题** |
| **遗漏的高优隐患** `official_report_cache.py:145,268` | Neon 在正文 3.7 节曾提及，但**未列入改进梯队** | [official_report_cache.py:145,268](file:///E:/Codex/2026-07-11/chatgpt-conversation-6a5202e1-78d0-83ec-bcce-2/outputs/jingdezhen_briefing_refactor/official_report_cache.py#L145) 只捕获 `(OSError, OfficialReportCacheError, ValueError)`；但 `generate_weekly_charts.py:1904,2042` 传入的 `validate_prior_city_month` 与 `validate_county_comparison_export` 抛出 `WeeklyChartError(RuntimeError)`，且 `daily_official_validators.py:179` 调 `parse_dust_accumulation` 抛出 `DailyChartError(RuntimeError)`。若缓存或历史归档文件损坏/范围不符，**将直接异常中断而非回退重下** | **已确认潜在运行缺陷（应入第一梯队）** |

> 注：报告第 5.2 节所列“不确定性第 3 条”（`daily_ledger_only.py:102-123` 加载与导入顺序）：经核查 [city_daily_ledger.py:325-428](file:///E:/Codex/2026-07-11/chatgpt-conversation-6a5202e1-78d0-83ec-bcce-2/outputs/jingdezhen_briefing_refactor/city_daily_ledger.py#L325-L428) 与 [generate_daily_charts.py:2857](file:///E:/Codex/2026-07-11/chatgpt-conversation-6a5202e1-78d0-83ec-bcce-2/outputs/jingdezhen_briefing_refactor/generate_daily_charts.py#L2857-L2861)，`import_excel_manual_overrides` 只把 Excel 变更写入 `overrides_path` 并不改写 `city_ledger_path`，后续 `build_payload_from_prepared_daily_data` 会再调 `apply_excel_manual_overrides` 合入 `daily`，因此加载与导入顺序本身逻辑自洽；该函数的真实问题是名称 `load_*` 隐藏了调 Node 写盘副作用，以及 `import_excel_manual_quality_actions` 会原地更新 `hourly_ledger_path`。

---

### （三）源码导航体系审查（`FUNCTION_MAP.md`）

1. **核心调用关系与流程图准确性**：
   - 第 3 节“34 个重要函数详细调用关系表”经抽样与交叉检索，行号、上下游调用者/被调用方、数据交接及测试引用文件**高度可靠**（仅 A5 行受前述定性偏差影响）。
   - 第 4 节专门区分“静态直接确认 / 动态回调与子进程 / 静态不可确认盲区（批处理快捷方式、`.mjs`/`.ps1` JSON 键名契约、`getattr`、测试 `patch.object`）”，有效防止开发者把静态扫描误当成真实运行时全貌。
   - **流程图与总图局部瑕疵**：
     - 第 1.2 节 Mermaid 总图将 `daily_official_validators.py` 与 `pollutant_source_policy.py` 放进 `subgraph L4["L4 台账 / 缓存 / 校验"]`，图中**完全缺失 `L3` 子图**，与第 1.1 节五层表自相矛盾；且未画出 `forecast_backtest.py`、`forecast_2345_replay.py`、`organize_daily_archives.py`、`build_advice_library.py` 及 `chart_runtime/` 下 2 个 `.py` 模块的依赖关系。
     - 流程 2（每日五图）省略了 `run()` 中 `--download-only` 提前返回分支（L3617）；流程 4（噪声）省略了 `noise_menu.py::update_persistent_noise_records`（L402）调 Node 同步持久化台账的关键步骤；流程 5（预测晚间流程）省略了 `apply_open_meteo_prediction_weather`（L5279）与 `generate_hourly_weather_material`（L5305），而这两步对理解“气象文本源 vs 模型数值源分离原则”至关重要。

2. **面向“有 Python 数据分析经验但缺少系统工程经验的学习者”的实用价值评估**：
   - **前 4 节（约 330 行）价值极高**：相当于一份“系统架构说明书”，用 5 条主流程 Mermaid 图和 34 个枢纽函数表回答了数据分析者最头疼的问题——“文件从哪来、算完写到哪、为什么这里要加锁、改这个函数会炸掉哪些测试”。
   - **第 5 节（L331–1228，约 900 行，占全文 73%）存在严重信息堆积**：
     - 把 734（实漏 14）个函数的机械索引直接内嵌在导航地图同一文件里，大量行充斥着自动生成的 `"模块内部辅助/业务函数"` 无效占位描述，且参数签名被截断、没有调用者/被调用者列，既不适合从头阅读，又在任何一次源码增删行数后导致数百个 `Lxxx` 行号过时。
     - **维护建议**：将 `FUNCTION_MAP.md` 瘦身为精简的“架构总图与枢纽索引（仅保留第 1–4 节）”，把自动生成的全量索引拆到独立文件（如 `docs/FUNCTION_INDEX.md`），避免人工维护内容与脚本生成内容混在同一份文件里互相污染。

---

### （四）AST 分析工具审查（`tools/generate_function_map.py`）

本次审查使用 `.venv\Scripts\python.exe` 将 `tools/generate_function_map.py` 输出至系统临时目录（未修改或覆盖任何仓库文件），实际运行结果与源码逐行核查发现以下问题：

1. **安全性确认（通过）**：全程仅调用 `ast.parse()` 读取源码文本，不执行 `import` 或动态求值，不修改任何业务源码、测试或数据文件。
2. **已验证的漏报与误报清单**：

| 问题类型 | 源码位置 | 实测现象与证据 | 影响评估 |
| :--- | :--- | :--- | :---: |
| **漏报嵌套函数（14 个）** | `collect_defs` (L395-425) | 仅遍历 `ClassDef` 与 `FunctionDef` 的直接子节点，不递归 `If`/`Try`/`For`/`With`；实测总函数 **748**，工具仅输出 **734** | **高**（遗漏 `download_payload` 内 7 个核心闭包） |
| **副作用误报** | `FILE_IO_CALLS` (L38-54) & L287 | 不判断对象类型，只要调用 `.copy()`/`.save()`/`.move()` 即判为 `"文件I/O"`；实测 `download_center.py::environment()` 因 `os.environ.copy()` 被标为 `"文件I/O"` | **中**（污染纯函数判断） |
| **子进程目标误报** | `analyze_body` (L327-330) | 匹配函数体内任意以 `.py`/`.ps1`/`.mjs` 结尾的字符串；实测 `daily_briefing_lite.py::require_project()` 仅做 `.is_file()` 检查却被标记 3 个 `subprocess_targets` | **中** |
| **测试引用严重误报** | `scan_test_references` (L361-373) | 用正则 `\b[A-Za-z_][A-Za-z0-9_]*\b` 匹配测试文件任意单词，不区分模块与导入来源；实测 `forecast_2345_replay.py::error` 被挂上 `test_forecast_backtest.py` 与 `test_noise_pipeline.py`；`source_noise_download.py::text` 被挂上 7 个无关测试文件；11 个模块的 `parse_args` 均被挂上相同的 3 个测试文件 | **高**（高估或错估改动风险） |
| **导入与回调解析局限** | `collect_file_imports` (L198-232) & L309-324 | 忽略 `ImportFrom.level`（`source_noise_download.py` 的 `from .source_noise_login import ...` 仅靠文件名无重名侥幸命中）；不支持 `pkg.mod.func()` 与跨类实例方法调用；回调检测依赖 `callees` 遍历顺序，且 `lambda` 包裹的回调（如 `acquire_official_report(..., validator=lambda p: ...)`）会被记成直接调用 | **中** |
| **职责推断失真** | `infer_role` (L140-195) | 死板匹配前缀导致 `briefing_launcher.py::download_center` 被标为 `"从外部平台下载数据"`、`capture_response` 被标为 `"截取页面或验证码图像"` | **低** |

3. **复杂度与长期维护价值评估**：
   - 607 行规模中有相当篇幅用于编写低精度的启发式标签（`side_effects`、`subproc_targets`、`test_files` 正则、`infer_role` 字典）。对于缺乏系统开发经验的学习者，这类“看起来很智能、实则有误报”的字段反而容易误导风险判断。
   - **保留价值**：若删除或降级上述启发式推断，修复 `collect_defs` 全 AST 递归，将其收口为约 250~300 行的“精确函数清单 + 模块级导入图生成器”，仍具备长期维护价值。

---

## 四、对 Neon 研究结论的认可、修正与反对意见汇总

1. **明确认可**：
   - 保持 `download_text_report`、`materialize`、`run_visible`、旧菜单函数及 175 个 JSON 载荷 `dict` 不强行改名的克制策略；
   - 对 `city_daily_ledger.py::missing_dates` `Iterable` 耗尽风险、`generate_daily_charts.py::crop_rendered_pngs` 日期形参误导、`generate_weekly_charts.py` 跨模块导入私有符号与 `validate_station_week_file -> bool` 契约失真的发现；
   - `FUNCTION_MAP.md` 中先区分静态直接调用、动态回调、子进程与跨语言脚本再画导航图的方法论。
2. **要求修正**：
   - 统计基线由 **734 函数** 修正为 **748 函数（670 顶层 + 29 方法 + 49 嵌套）**；
   - 修订日期参数规范：保留 `cutoff`/`cutoff_date`（周截断日）、`run_day`（预测当日采样日）、`output_date`（输出归档日）、`policy_date`（月度审核切换日），各自服务明确语义，不与 `target_date` 混为一谈；
   - 将 **A4**（`@platform_locked` 误挂 `main()`）扩展覆盖噪声模块 3 个入口；将 `official_report_cache.py` 未捕获 `RuntimeError` 子类校验异常的问题正式提升为高优先级缺陷。
3. **明确反对**：
   - **反对**将 `daily_briefing_lite.py:108`（A5）认定为功能缺陷并优先修复；
   - **反对**将 `TypeAlias` 美化（A6）排在真实缓存回退缺陷和接口隐患前面；
   - **反对**按 Neon 推荐把 `download_center.py`（A1）作为首个重构试点（详见第五节）；
   - **反对**把 900 行机械表格与手写业务流程图混编在同一份 `FUNCTION_MAP.md` 中。

---

## 五、独立建议的后续重构顺序

### 第一个局部重构实践建议：**`city_daily_ledger.py::missing_dates` 与 `official_report_cache.py` 校验回退契约**（而非 `download_center.py`）

- **为什么不选 Neon 推荐的 `download_center.py`（A1）作为第一站？**  
  `download_center.py` 全文仅 236 行、生产环境 0 处 `import`、当前功能完全正常；改它属于“纯代码整洁度练习”，虽然安全但**不解决任何实际运行隐患**。
- **为什么首推 `city_daily_ledger.py::missing_dates`（或紧接 `official_report_cache.py`）？**  
  1. **真实业务防错收益最高**：`missing_dates` 被简报、每日五图、每周七图 3 条核心流水线共 13 处引用，收紧 `cities: Sequence[str]` 并在入口 `tuple(cities)` 只需 2 行改动，即可彻底消除传生成器静默漏日的隐患且 100% 向后兼容；
  2. **闭环验证最干净**：`tests/test_data_ledgers.py` 与 `tests/test_daily_local_reuse.py` 已覆盖台账与缓存逻辑，可先写复现失败测试（传入生成器 / 抛出 `WeeklyChartError` 的校验器），再实施极小修复验证通过，适合学习者以最小成本掌握“测试驱动的防御性重构”。

### 建议推进路线（4 个阶段）

1. **阶段一：高价值、极低风险的真实契约修复（先修隐患，不改行为架构）**
   - 修 `city_daily_ledger.py::missing_dates` 的 `Iterable` 耗尽问题（并检查 `daily_ledger_only.py:79` 的 `cities` 注解）。
   - 修 `official_report_cache.py:145,268` 与校验器的异常契约（确认缓存/历史候选校验失败抛出 `DailyChartError`/`WeeklyChartError` 时应安全回退而非直接崩溃）。
   - 对齐 `generate_daily_charts.py:2794 crop_rendered_pngs`（及核查 `L2408 new_run_directory`）的 `output_date` 参数名。
   - 下沉 `@platform_locked`（覆盖 `login_portal.py:716` 及 `noise_download.py:997`、`noise_login.py:233`、`download_noise_rate_samples.py:57`），避免 `--help`/参数错误抢占跨进程锁；清理确定无调用的死函数 `login_portal.py:571 login_error_is_present`。
2. **阶段二：规范与导航体系工具校准（磨利工具再大规模动代码）**
   - 修订 `python_function_design_standard.md` 日期词表与五层边界说明。
   - 修复 `tools/generate_function_map.py` 的 `collect_defs` 漏报与主要误报（`copy`、`.py` 字面量、测试正则），将 `FUNCTION_MAP.md` 第 5 节拆分为独立生成物并修正第 1.2 节 Mermaid 缺漏。
3. **阶段三：跨模块耦合与结构清理（结合业务维护推进）**
   - 处理 `download_center.py` 局部整洁化（删未用 `import sys`、消除 `main()` 冗余调用、拆分 `run_parallel()`）。
   - 抽取共享 Excel 矩阵读取辅助，消除 `generate_weekly_charts.py:50-51` 对 `generate_daily_charts` 私有符号的跨模块导入；修正 `validate_station_week_file -> bool` 返回契约。
   - 逐步处理 `test_bailian_vision.py` 模块命名与 `extract_json_text` 命名冲突（B1）、`noise_briefing/*.py` 支持 `argv` 传参（B5）。
4. **阶段四：不急于实施或明确搁置项**
   - 不对 `daily_briefing_lite.py:108` 做“补 `--date` 缺陷修复”（如顺手统一写法可作低优附带项）；
   - 不对 `briefing_launcher.py` 老菜单函数、`download_text_report`、`materialize` 及 JSON 载荷 `dict` 做强行改名或 dataclass 封装；
   - 不急于拆分 `build_live_payload`、`download_payload`、`run_evening` 等数百行流程编排函数，待未来有明确新增功能需求时再局部抽离步骤。

---

## 六、核查范围、实际执行操作与尚未验证事项

### 1. 本轮实际核查范围与执行操作
- **完整通读 4 份交付文件**：`python_function_design_standard.md`（145 行）、`full_project_function_audit.md`（193 行）、`FUNCTION_MAP.md`（1,228 行）、`tools/generate_function_map.py`（607 行）。
- **重点核查生产源码与测试**：通过读取与全仓符号检索核查了 `download_center.py`、`daily_briefing_lite.py`、`city_daily_ledger.py`、`daily_ledger_only.py`、`daily_official_validators.py`、`official_report_cache.py`、`login_portal.py`、`platform_access_lock.py`、`pollutant_source_policy.py`、`output_directory.py`、`station_daily_ledger.py`、`build_advice_library.py`、`test_bailian_vision.py`、`briefing_launcher.py`、`generate_briefing.py`、`generate_daily_charts.py`、`generate_weekly_charts.py`、`forecast_system.py`、`noise_briefing/noise_download.py`、`noise_briefing/noise_login.py`、`noise_briefing/noise_menu.py`、`noise_briefing/noise_generate.py`、`noise_briefing/source_noise_download.py`、`tools/README.md`，以及 `tests/test_download_center.py`、`tests/test_platform_access_lock.py`、`tests/test_platform_download_scheduling.py`、`tests/test_daily_charts.py`、`tests/test_daily_local_reuse.py`。
- **只读运行与安全测试验证**：
  - 使用 `.venv\Scripts\python.exe` 将 `tools/generate_function_map.py` 导出至临时目录执行验证（运行后已清理临时文件）：确认输出 `32` 模块、`734` 函数，且其 Markdown 输出与 `FUNCTION_MAP.md` 第 5 节完全一致；同时通过独立 AST 脚本遍历确认全仓真实函数定义为 **748 个**，精准定位 14 个遗漏函数与多类误报实例。
  - 运行只读/Mock 单元测试 `tests.test_download_center`、`tests.test_platform_access_lock`、`tests.test_platform_download_scheduling` 共 **14 个用例**，全部通过（`Ran 14 tests in 6.052s / OK`）。
  - 执行 `git diff -- download_center.py tests/test_download_center.py` 确认未提交日期传递修复完整保留。

### 2. 尚未验证事项
- 未运行涉及真实历史归档夹具或长耗时的其余 **13 个**测试文件（`test_briefing.py`、`test_daily_charts.py`、`test_daily_local_reuse.py`、`test_data_ledgers.py`、`test_forecast_backtest.py`、`test_forecast_exports.py`、`test_forecast_system.py`、`test_helpers.py`、`test_noise_pipeline.py`、`test_organize_daily_archives.py`、`test_output_directory.py`、`test_station_daily_ledger.py`、`test_weekly_charts.py`）。
- 未逐行通读 `forecast_system.py`、`generate_daily_charts.py` 与 `generate_weekly_charts.py` 中与本次审查无直接争议的内部计算段（例如 Docx XML 细粒度渲染与图表坐标裁剪细节）。
- 未对 `chart_runtime/*.mjs`、`*.ps1` 与外部 `.bat` 文件做完整跨语言 JSON 键名依赖审计。

---

## 七、独立审查意见闭环复核结论（2026-12-10）

### 1. 复核对象与验证依据
本轮针对 Neon 根据上述 10 项意见完成修订并迁入工作区的 5 份成果进行了逐项复核：
- [docs/python_function_design_standard.md](file:///E:/Codex/2026-07-11/chatgpt-conversation-6a5202e1-78d0-83ec-bcce-2/outputs/jingdezhen_briefing_refactor/docs/python_function_design_standard.md)（v2.1，97 行）
- [docs/full_project_function_audit.md](file:///E:/Codex/2026-07-11/chatgpt-conversation-6a5202e1-78d0-83ec-bcce-2/outputs/jingdezhen_briefing_refactor/docs/full_project_function_audit.md)（v2，85 行）
- [FUNCTION_MAP.md](file:///E:/Codex/2026-07-11/chatgpt-conversation-6a5202e1-78d0-83ec-bcce-2/outputs/jingdezhen_briefing_refactor/FUNCTION_MAP.md)（351 行）
- [docs/FUNCTION_INDEX.md](file:///E:/Codex/2026-07-11/chatgpt-conversation-6a5202e1-78d0-83ec-bcce-2/outputs/jingdezhen_briefing_refactor/docs/FUNCTION_INDEX.md)（913 行，含 748 条函数索引记录）
- [tools/generate_function_map.py](file:///E:/Codex/2026-07-11/chatgpt-conversation-6a5202e1-78d0-83ec-bcce-2/outputs/jingdezhen_briefing_refactor/tools/generate_function_map.py)（312 行）

**独立实测结果**（使用 `.venv\Scripts\python.exe` 将 `tools/generate_function_map.py` 导出至系统临时目录并校验后清理）：
- AST 统计输出：`{"file_count": 32, "total_functions": 748, "kind_counts": {"top_level": 670, "method": 29, "nested": 49}}`，与独立全 AST 遍历计数（`748`）完全一致，此前漏报的 14 个嵌套函数全部补齐。
- 临时目录生成的 Markdown 索引与仓内 `docs/FUNCTION_INDEX.md` 完全一致；`ast.json` 已移除 `side_effects`、`subprocess_targets`、`test_files`、`role` 等误报启发式字段；`noise_briefing/source_noise_download.py` 相对导入依赖正确解析为 `['noise_briefing/source_noise_login.py']`。
- 核对 `FUNCTION_MAP.md` 第 1.2 节 Mermaid 图：全部 32 个生产 `.py` 模块及 `module_dependencies` 中的所有 `import` 边均已覆盖。

### 2. 10 项审查意见闭环核查表

| 编号 | 原审查意见要点 | 修订解决情况 | 是否引入新问题 | 核查结论 |
| :---: | :--- | :--- | :---: | :---: |
| **1** | 函数统计漏报 14 个（734 → 748） | `collect_functions_in_tree` 全 AST 递归修复；四份文档基线统一为 748（670/29/49） | 否（仅 `audit.md:16` 将 `perform_download` 写作 L1978，实际行号为 L1984，索引正确） | **已闭环** |
| **2** | AST 工具 4 类误报及相对导入忽略 `level` | 已移除易误报启发式字段并重写至 312 行；补齐 `resolve_import_from` 相对导入解析与嵌套 `qualname` 链路 | 否（仅依赖 `Path.stem` 短名兜底时需注意同名文件，目前 32 模块无冲突） | **已闭环** |
| **3** | 日期参数错误合并 `cutoff`/`run_day`/`output_date`/`policy_date` | `docs/python_function_design_standard.md` 第 3.1 节已拆分为 7 类独立业务口径，并补充 `forecast_system.py` `--reference-date` 内部歧义警示 | 否 | **已闭环** |
| **4** | **A5 误判**：`daily_briefing_lite.py:108` 非缺陷 | 已从第一梯队移除，归入第三梯队“非缺陷的显式风格差异”，`FUNCTION_MAP.md` 同步修正 | 否 | **已闭环** |
| **5** | 遗漏高优隐患：`official_report_cache.py:145,268` 未捕 `RuntimeError` 子类 | 已正式列入第一梯队 **P1-2**，写入 `FUNCTION_MAP.md` 与规范校验器异常契约 | 否 | **已闭环** |
| **6** | **A4 漏报**：噪声 3 个入口同样将 `@platform_locked` 挂在 `main()` | **P1-3** 已扩展覆盖全部 4 个入口模块（`login_portal`、`noise_download`、`noise_login`、`download_noise_rate_samples`） | 否 | **已闭环** |
| **7** | **A6**（`TypeAlias`）不应排在真实缺陷前 | 已降级至第二梯队 **P2-6** | 否 | **已闭环** |
| **8** | `FUNCTION_MAP.md` 索引过载、Mermaid 缺 L3 与 6 模块、3 处流程缺分支 | 已拆出 `docs/FUNCTION_INDEX.md`；`FUNCTION_MAP.md` 瘦身为 351 行，补齐 L3 子图、32 模块及流程 2/4/5 关键分支 | 否 | **已闭环** |
| **9** | PEP 3102/257 归类、反过度设计与五层现实边界 | 已在 `docs/python_function_design_standard.md` 明确修正归类、非强制边界与 L4 调 Node `.mjs` 等现实边界 | 否 | **已闭环** |
| **10** | 首个重构实践候选选择（方案一 vs 方案二） | `docs/full_project_function_audit.md` 第四节客观对比并列保留两套方案，未擅自实施 | 否 | **保留双方意见，待用户决定** |

### 3. 最终验收意见

- **验收结论：通过。**
- **依据**：此前指出的 9 项事实、口径与工具精度问题已全部在工作区正式交付物中准确解决，且经实际源码与 AST 工具运行验证可信，未引入新的实质性缺陷；第 10 项关于首个局部重构顺序的分歧已按要求客观保留双方方案对比，交由用户最终拍板。两处极细微文字瑕疵（`docs/full_project_function_audit.md:16` `perform_download` 标注 `L1978` 应为 `L1984`；`PROJECT_PROGRESS.md` 将 913 行/748 条目的 `docs/FUNCTION_INDEX.md` 简称为“748 行”）不影响工程使用与正式验收，研究阶段可正式收尾。
