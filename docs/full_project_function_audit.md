# `jingdezhen_briefing_refactor` 全项目（32 模块 / 748 函数）审查报告与独立审查闭环记录（v2）

> **工作区**：`E:\Codex\2026-07-11\chatgpt-conversation-6a5202e1-78d0-83ec-bcce-2\outputs\jingdezhen_briefing_refactor`  
> **修订说明**：本版已完整吸收并核实 Hydrogen [INDEPENDENT_REVIEW.md](../INDEPENDENT_REVIEW.md) 的全部技术审查意见，修正函数统计基线（734 → 748）、重新校准高优先级问题清单、补充首个重构任务双方案客观对比，并正式迁入项目工作区 `docs/`。  
> **执行约束**：全程未修改任何业务源码与现有业务测试，未实施重构，未操作 Git；`download_center.py` 与 `tests/test_download_center.py` 中既有未提交修改完整保留。

---

## 一、统计口径修正：748 个函数（670 顶层 + 29 类方法 + 49 嵌套）

初版 AST 扫描因 `collect_defs()` 仅遍历 `ClassDef`/`FunctionDef` 直接子节点、未递归进入 `If`/`Try`/`For`/`With` 控制流块，漏报了 **14 个嵌套函数**。修复 [tools/generate_function_map.py](../tools/generate_function_map.py) 后经全仓实测与针对性断言验证，准确基线为：

$$748\text{（总函数定义）} = 670\text{（顶层函数）} + 29\text{（类方法）} + 49\text{（嵌套函数/闭包）}$$

**补回的 14 个控制流内嵌套函数**：
- `generate_weekly_charts.py`（7 个，均位于 `download_payload` 内）：`download_missing_city_range` (L1838)、`validate_prior_city_month` (L1904)、`download_prior_city_month` (L1911)、`download_missing_station_range` (L1975)、`download_missing_station_range.<locals>.perform_download` (L1978)、`validate_county_comparison_export` (L2042)、`download_county_comparison` (L2046)。
- `noise_briefing/noise_download.py`（4 个）：`set_visible_date_inputs.<locals>.click_day.<locals>.month_index` (L304)、`export_excel.<locals>.visible_button` (L441)、`export_excel.<locals>.wait_until_export_enabled` (L448)、`normalize_noise_query_export.<locals>.level_and_status` (L680)。
- `generate_daily_charts.py`（1 个）：`download_text_report.<locals>.open_report_from_navigation` (L1841)。
- `forecast_backtest.py`（1 个）：`history_baseline.<locals>.average` (L177)。
- `forecast_system.py`（1 个）：`train_model.<locals>.mean_tail` (L1723)。

---

## 二、独立审查意见逐项处理矩阵（闭环记录）

| 序号 | Hydrogen 审查意见要点 | 是否接受 | 源码实证与判断依据 | 实际修订内容 | 验证结果 | 尚未解决的分歧 |
| :---: | :--- | :---: | :--- | :--- | :--- | :--- |
| **1** | 函数统计漏报 14 个（实测 748 vs 报告 734） | **完全接受** | 复测确认 `collect_defs` 漏扫 `If`/`Try`/`For` 块内 14 个嵌套函数（含 `download_payload` 内 7 个闭包及双重嵌套 `month_index`） | 重写 `tools/generate_function_map.py::collect_functions_in_tree` 全 AST 递归；更新 `FUNCTION_MAP.md`、`docs/FUNCTION_INDEX.md` 及本报告基线为 **748** | 针对性脚本断言通过：32 模块、748 函数、14/14 漏报闭包全部命中 | 无 |
| **2** | AST 工具存在多类误报（`copy` 判文件 I/O、`.py` 判子进程、测试裸正则、相对导入忽略 `level`、死板 `infer_role`） | **完全接受** | 核实 `os.environ.copy()` 确被误标文件 I/O、`require_project` 被误标子进程、裸正则导致 `error`/`text`/`parse_args` 挂上无关测试 | 精简 `tools/generate_function_map.py` 至 ~255 行，移除 4 类低精度启发式字段，补齐 `ImportFrom.level` 相对导入解析，索引说明列仅输出源码真实 docstring 首行 | 针对性断言通过：相对导入（真实+合成用例）准确命中、无启发式误报键、`docs/FUNCTION_INDEX.md` 精确 748 行 | 无 |
| **3** | 日期规范错误合并 `cutoff`/`run_day`/`output_date`/`policy_date` | **完全接受** | 源码核实：`cutoff` 为上周日（`last_completed_sunday`），`run_day` 次晨等于 `reference`，`output_date` 在 `--sample` 等于 `target_date`，`--reference-date` 在 `hourly-weather` 为起始日 | 全面重写 `docs/python_function_design_standard.md` 第 3.1 节日期词表，保留 7 类独立口径并标明业务边界与警示 | 文档回读核实，与 `generate_weekly_charts.py`、`forecast_system.py`、`generate_daily_charts.py` 源码一致 | 无 |
| **4** | **A5 误判**：`daily_briefing_lite.py:108` 漏传 `--date` 并非缺陷 | **完全接受** | 核实 `daily_briefing_lite.py:112` 已传 `--report-date`，而 `generate_daily_charts.py:3583` 默认 `target_date = publication_date - 1`，逻辑正确（与原 `download_center.py` 漏传 `--report-date` 相反） | 从第一梯队移除 A5，归类为“非缺陷的显式风格差异”；同步修正 `FUNCTION_MAP.md` 第三节说明 | 源码行号与行为核实完毕 | 无 |
| **5** | 遗漏高优隐患：`official_report_cache.py:145,268` 未捕获 `RuntimeError` 子类校验异常 | **完全接受** | 源码核实：`official_report_cache.py:145,268` 仅捕 `(OSError, OfficialReportCacheError, ValueError)`，而周图/日图校验器抛出 `WeeklyChartError`/`DailyChartError`（均继承 `RuntimeError`），缓存/历史候选失效会直接崩溃而非回退 | 正式提升为**第一梯队 #2（P1-2）**核心防错修复项，并写入 `FUNCTION_MAP.md` 与规范校验契约 | 源码 L145、L268 复核确认 | 无 |
| **6** | **A4 漏报同类项**：除 `login_portal.py:716` 外，噪声 3 个入口也把 `@platform_locked` 挂在 `main()` | **完全接受** | 源码确认 `noise_download.py:997`、`noise_login.py:233`、`download_noise_rate_samples.py:57` 均挂在 `main()` | 将 A4 扩展覆盖全部 **4 个入口模块** | 4 处源码行号核实确认 | 无 |
| **7** | **A6**（`CityDailySeries` `TypeAlias`）属风格美化，不应排在真实缺陷前 | **完全接受** | `TypeAlias` 不改变运行时行为，确实应排在真实接口隐患与运行缺陷之后 | 将 A6 降级至第二梯队（B6） | 已反映在修订版梯队表 | 无 |
| **8** | `FUNCTION_MAP.md` 混编 900 行机械索引过载；Mermaid 总图缺 L3 与 6 个模块、3 条流程图略关键分支 | **完全接受** | 复核 `FUNCTION_MAP.md` L1.2 确缺 L3 子图与 6 模块；流程 2/4/5 确漏 `--download-only`、`update_persistent_noise_records`、`apply_open_meteo_prediction_weather` | 拆出独立文件 `docs/FUNCTION_INDEX.md`（748 行）；瘦身 `FUNCTION_MAP.md` 为 ~220 行精简架构总图并补齐全部 32 模块与 3 处关键分支 | 回读核实全部 32 模块与分支均已补全 | 无 |
| **9** | 规范分级、反过度设计与五层模型现实边界 | **完全接受** | PEP 3102 仅定义 `*` 语法；中文陈述式 docstring 更贴合本项目；L4 确调 Node `.mjs`；不应对已有 `*` 的函数硬包 17 字段 dataclass | 修订 `docs/python_function_design_standard.md` 第一、二、三、四节，明确边界与非强制性 | 文档回读核实 | 无 |
| **10** | 首个重构实践候选：`download_center.py` vs `missing_dates` + `official_report_cache.py` | **部分接受（保留双方案供用户拍板）** | 从**真实业务防错与闭环测试价值**看，Hydrogen 推荐的 `missing_dates` + `official_report_cache.py` 显著优于 `download_center.py`；但从**零经验学习者练习“函数职责拆分”**视角，`download_center.py` 仍有独立的教学价值 | 在本报告第四节提供两套方案的客观四维对比，**暂不实施**，交由用户按“先修真隐患”还是“先练职责拆分”自主决策 | 对比表已覆盖工程价值、学习价值、风险与验证难度 | **唯一保留分歧**：首站目标侧重“真实防错（方案一）”还是“教学式职责拆分（方案二）”，待用户确认 |

---

## 三、校准后的分级改进候选清单

### 第一梯队：真实运行/接口隐患（优先修复，小范围、极低风险）

| 编号 | 位置与对象 | 真实定性 | 问题描述与源码依据 | 影响面与风险 |
| :---: | :--- | :---: | :--- | :--- |
| **P1-1** | [city_daily_ledger.py:172-191](../city_daily_ledger.py#L172-L191) `missing_dates` | **已确认接口隐患** | `cities: Iterable[str]` 在 `while day <= end_date` 内层循环反复遍历，传入生成器会在第 1 天后静默漏判后续日期 | 跨 3 条主线 13 处引用；保留函数名，改 `Sequence[str]` + 入口 `tuple(cities)`，**100% 向后兼容** |
| **P1-2** | [official_report_cache.py:145,268](../official_report_cache.py#L145) `_cached_entry` / `acquire_official_report` | **已确认潜在运行缺陷** | 只捕获 `(OSError, OfficialReportCacheError, ValueError)`，但周图/日图校验器抛出 `WeeklyChartError` / `DailyChartError`（`RuntimeError` 子类），缓存或历史文件损坏时直接崩溃而非回退重下 | 跨日图/周图 2 条核心缓存链路；修改异常捕获契约风险极低，可先写单测复现 |
| **P1-3** | `login_portal.py:716`、`noise_download.py:997`、`noise_login.py:233`、`download_noise_rate_samples.py:57` | **已确认并发锁位置缺陷** | 4 个模块均把 `@platform_locked` 挂在 `main()` 入口，导致 `--help` 或参数报错也会抢占跨进程平台锁并输出锁日志 | 仅限 4 个 CLI 入口内部下沉锁位置，不改变正常执行行为 |
| **P1-4** | [generate_daily_charts.py:2794](../generate_daily_charts.py#L2794) `crop_rendered_pngs`（及核查 L2408 `new_run_directory`） | **命名误导隐患** | `run()` L3636 传入汇报日 `output_date`，但形参名为 `target_date`（与统计日口径冲突） | 全仓调用均为位置传参（含 `test_daily_charts.py:832`），极低风险 |
| **P1-5** | [login_portal.py:571](../login_portal.py#L571) `login_error_is_present` | **零调用死代码** | 全仓（含测试）0 处引用，且与 `bool(login_error_text(page))` 重复 | 极低风险清理 |

### 第二梯队：结构整洁与跨模块耦合优化（逐步推进）

| 编号 | 位置与对象 | 真实定性 | 问题描述与建议 |
| :---: | :--- | :---: | :--- |
| **P2-1** | [download_center.py](../download_center.py) | **代码设计与可读性优化** | 删未用 `import sys`、消除 `main()` L223 冗余调用 `commands()`、提炼任务常量并拆分 `run_parallel()`（88 行）内部辅助函数；`environment()` → `build_subprocess_env()` |
| **P2-2** | `generate_weekly_charts.py:50-51,549` | **跨模块私有耦合与契约失真** | 跨模块导入 `generate_daily_charts._column_index`/`_find_header_row`；`validate_station_week_file -> bool` 永不返回 `False` |
| **P2-3** | `test_bailian_vision.py`（模块名与 `extract_json_text` L52） | **命名误导** | 生产视觉客户端以 `test_` 开头；`extract_json_text` 实际返回解析后的 Python 对象（需同步更新 `forecast_system.py` 导入） |
| **P2-4** | `briefing_launcher.py:615` (`generate_noise_briefing_for_date`) & `L362` (`sms_only`) | **名实不符** | 前者仅 `--download-only`（被 7 处测试 Mock），后者同时跑简报与短信 |
| **P2-5** | `noise_briefing/*.py` CLI 与认证封装 | **可测性优化** | 5 个脚本 `parse_args()`/`main()` 不接收 `argv`；`noise_download.py:139 authenticated` 宜逐步收敛为 `@contextmanager` |
| **P2-6** | `city_daily_ledger.py` 等 `CityDailySeries` `TypeAlias` & 重复工具 | **可读性与去重** | 引入类型别名；后续按需合并 4 处 `_read_xls_matrix` 与预测域重复误差/风向工具 |

### 第三梯队：明确保留现状（不盲目改动）
- `daily_briefing_lite.py:108`（已传 `--report-date`，下游默认推导 `target_date`，非缺陷，无需专程修复）。
- `download_center.py::run_visible()`、`city_daily_ledger.py::materialize()`、`briefing_launcher.py` 老菜单入口、`generate_daily_charts.py::download_text_report()`（保留名称）、全仓 JSON 载荷 `dict`、以及未有新需求时的数百行编排函数（`build_live_payload` / `download_payload` / `run_evening`）。

---

## 四、首个重构实践任务双方案对比（暂不实施，待用户选定）

| 评估维度 | 方案一（Hydrogen 推荐）：`missing_dates` + `official_report_cache.py` 契约修复 | 方案二（Neon 原推荐）：`download_center.py` 职责拆分与常量收口 |
| :--- | :--- | :--- |
| **工程价值** | **高**：直接消除 2 个真实接口/运行隐患（13 处引用的生成器耗尽风险 + 缓存校验抛 `RuntimeError` 子类时不回退崩溃） | **中低**：`download_center.py` 仅 236 行、生产 0 处 `import`、当前无功能故障，属于纯可读性与结构整洁度改善 |
| **学习价值** | **高（偏防御性工程与 TDD）**：非常适合练习“先写复现失败的最小单测 → 极小改动修复契约 → 回归验证”的严谨闭环 | **高（偏模块化与职责拆分）**：非常适合练习“88 行函数拆职责、消除闭包隐式改外层字典、提炼单一事实常量、消除冗余调用” |
| **修改风险** | **极低**：`missing_dates` 仅改 2 行且 100% 向后兼容；`official_report_cache` 仅收窄/扩展异常回退边界，不改正常路径 | **极低**：对外函数签名与现有 4 个并行/调度测试均可保持零破坏 |
| **验证难度** | **极低（离线秒级验证）**：直接复用 `tests/test_data_ledgers.py` 与 `tests/test_daily_local_reuse.py`，新增 2 个纯离线单测即可闭环 | **极低（离线秒级验证）**：直接运行 `tests/test_download_center.py` 与 `tests/test_platform_download_scheduling.py`（约 6 秒） |

> **客观建议**：如果优先追求**真实防错收益与最小改动闭环**，应采纳**方案一**作为第一站，方案二作为紧随其后的第二站（职责拆分专项练习）。两项互不冲突，均待你确认后再按步实施。

---

## 五、核查透明度与已解决的不确定性
- **已解决原不确定性 #3**：经核查 `city_daily_ledger.py:325-428` 与 `generate_daily_charts.py:2857`，`daily_ledger_only.py:102-123` 中 `import_excel_manual_overrides` 只写 `overrides_path` 而不改 `city_ledger_path`，后续由 `apply_excel_manual_overrides` 合入 `daily`，加载与导入顺序逻辑自洽（其真实问题在于 `load_*` 命名隐藏了 Node 写盘与 `hourly_ledger_path` 更新副作用）。
- **仍保留的客观盲区**：3 个超大模块未逐行通读的内部辅助段，以及跨语言 `.mjs` / `.ps1` / VBA 对 JSON 键名的反向消费，仍需在触碰相关字段前单独核实。
