# 项目工程进度

更新时间：2026-12-11（Asia/Shanghai）；记录版本：20261211-05。

## 正式位置与维护规则

发布状态：本地已保存并回读核验；ChatGPT 项目资料区尚未上传，不能声称所有云端对话已可读取。已找到项目设置中的“添加文件供 ChatGPT 处理”入口，但操作时检测到用户正在使用窗口，未继续争用。以下副本规则为后续发布规则。

本文件与同目录 LEARNING_PROGRESS.md 为本地正式原件，位于 jingdezhen_briefing_refactor 根目录。ChatGPT 项目“重构(jingdezhen_briefing_login)”资料区使用同版本发布副本，不独立编辑。更新先接续原件、递增版本，再替换项目资料副本并核对版本；未同步时明确说明。不得在其他目录另建可独立维护的同名记录。云端副本不代表自动同步本地文件。

每次安排新任务前先读两份记录，核对阶段、负责人、前置条件及原定下一步。无法读取时如实说明；讲解、交付、审查、验收、提交和业务验证分别记录。

## 当前阶段与限制

当前阶段：**`download_center.py` 重构 Batch 1–5 已全部完成、验证（23/23）并正式验收提交（`download-center-batch5`）**；后续将按计划启动 **「防御性设计与代码简化专项」** 及全项目第一梯队真实接口修复（`city_daily_ledger.py::missing_dates` 与 `official_report_cache.py` 异常回退契约）。

当前协调者：GPT；本轮由 Hydrogen 协同完成 Batch 5 实施、23/23 测试验证、索引刷新与进度闭环，用户完成审查与菜单可读性校准验收。

允许：修订研究文档、源码导航文档、辅助 AST 脚本及进度记录。禁止：修改业务代码、修改现有业务测试、擅自实施重构、提交 Git 或执行真实下载业务。本次未修改任何业务源码与业务测试，未暂存、提交、回滚或清理既有改动。

## 工程状态

| 工作 | 当前状态 | 依据及边界 |
| --- | --- | --- |
| 原项目研究基线 | 已建立（历史记录） | REFACTORING_LOG.md 记载 main@45e32cb；原目录为相邻 jingdezhen_briefing_login，本次未修改原项目，未重新验证全部迁移一致性 |
| 独立重构环境 | 已完成初始化（历史记录） | 本地根目录、.git、.venv、chart_runtime 已存在；日志记载 Python/Node 隔离方案，本次未重新验证隔离性 |
| 测试基线 | 已建立，既有失败未清零 | 日志记载 290 tests，4 failures、31 errors；含一项假通过。具体缺样本、业务库等原因见日志，不能据此宣称当前全量通过 |
| 日期传参修复 | 已实施，当前未提交 | git diff 显示 download_center.py 新增 --report-date 及对应测试；此前报告无新增失败，本次未重跑验证。HEAD=a930701，当前分支另见实际 Git 查询 |
| Neon 命名与接口规范、全项目审查报告 | 已修订迁入工作区并**复核验收通过** | 正式原件为 `docs/python_function_design_standard.md`（v2.1）与 `docs/full_project_function_audit.md`（v2），10 项审查意见已闭环核实（仅首站选择保留双方案待拍板） |
| 函数地图、全量索引与生成工具 | 已同步至 Batch 5 终态 | 实测 `tools/generate_function_map.py` 输出 32 模块 / 752 函数（675/29/48），与 `docs/FUNCTION_INDEX.md`、`FUNCTION_MAP.md` 一致 |
| Hydrogen 独立审查与闭环复核 | 已完成并**给出最终验收通过意见** | `INDEPENDENT_REVIEW.md` 新增第七节复核结论，逐项确认 9 项技术问题已解决、无新引入实质性问题、第 10 项保留双方意见待用户决策 |
| GPT 汇总分歧 | 已完成闭环核对 | 详见 `docs/full_project_function_audit.md` 第二、四节及 `INDEPENDENT_REVIEW.md` 第七节 |
| 成果修订与最终验收 | **本地正式成果已验收通过**（云端资料区未同步） | 全部修订成果已通过独立复核验收；ChatGPT 项目资料区副本尚未上传同步 |
| 首个局部重构方案、实施与验证 | **Batch 1–5 全部验收结束；后续专项待启动** | 已完成 Batch 1–5（23/23 测试通过），`docs/FUNCTION_INDEX.md` 与 `FUNCTION_MAP.md` 已同步；下一步为“防御性设计与代码简化专项”及第一梯队接口契约修复 |

## 审查意见闭环与待验收事项

Hydrogen `INDEPENDENT_REVIEW.md` 全部 10 项审查意见已完成源码核实与文档/工具修订（明细见 `docs/full_project_function_audit.md` 第二节）：

1. **已闭环**：函数统计基线由 734 修正为 **748**（670 顶层 + 29 类方法 + 49 嵌套），14 个控制流内嵌套函数全部补齐并经针对性断言验证通过。
2. **已闭环**：`tools/generate_function_map.py` 精简为高精度只读索引器（移除 `copy` 文件 I/O、`.py` 子进程、测试裸正则、死板 `infer_role` 误报，补齐相对导入 `ImportFrom.level`），全量索引拆至 `docs/FUNCTION_INDEX.md`（748 条函数索引，913 行）。
3. **已闭环**：`docs/python_function_design_standard.md` 恢复 `cutoff`/`run_day`/`output_date`/`policy_date` 独立业务口径，修正 PEP 3102/257 归类，补充反过度设计边界与五层现实边界。
4. **已闭环**：`docs/full_project_function_audit.md` 移除 A5（`daily_briefing_lite.py:108` 非缺陷），将 `official_report_cache.py:145,268` 未捕 `RuntimeError` 子类校验异常提升至第一梯队，将 A4 锁错位扩展至全部 4 个入口模块，将 A6（`TypeAlias`）降级至第二梯队。
5. **已确认（由用户拍板）**：选定 `download_center.py` 作为第一个局部重构实践对象，按“命名规范化 → 常量与退出码 → 参数返回值与数据交接 → `run_parallel()` 拆分 → `main()` 编排”分 5 批独立实施与验收（暂不改业务代码）；`city_daily_ledger.py::missing_dates` 与 `official_report_cache.py` 契约修复顺延至后续批次处理。

## `download_center.py` 分批实施追踪清单（Batch 1–Batch 5）

完整设计、签名对照与并发兼容性论证见 `docs/download_center_refactor_plan.md`。后续由 Neon 逐批实施，每批独立验证、独立验收后再推进下一批：

| 批次 | 修改目标 | 涉及文件与函数 | 前置依赖 | 测试方法 | 验收条件 | 当前状态 |
| :---: | :--- | :--- | :--- | :--- | :--- | :---: |
| **Batch 1** | 函数命名规范化：`commands` → `build_commands`、`environment` → `build_subprocess_env`，同步更新调用方与测试 Mock | `download_center.py`（`environment`、`commands`、`run_visible`、`run_parallel`、`main`）；`tests/test_download_center.py`；`tests/test_platform_download_scheduling.py` | 全项目研究验收通过 | 符号检索旧名零残留 + `unittest` 跑 `test_download_center`、`test_platform_access_lock`、`test_platform_download_scheduling` | 无旧名残留；14 个既有用例全通过；未混入常量或结构改动 | **已验收** |
| **Batch 2** | 清理未用 `import sys`；提炼 `EXIT_*` 与任务常量，消除 `labels[:3]` 切片与重复菜单映射 | `download_center.py`（常量区、`build_commands`、`run_parallel`、`main`）；`tests/test_download_center.py` | Batch 1 验收通过 | 上述 3 个测试文件 + 新增常量一致性、`build_subprocess_env` 不污染全局 `os.environ`、缺解释器返 `2` 单测 | 无魔法退出码与 `labels[:3]` 切片；17/17 测试全通过 | **已验收** |
| **Batch 3** | 优化参数返回值与数据交接：闭包 `run_logged` 提升为 `_run_logged -> int`；第一轮并发改为 `ThreadPoolExecutor` 显式回收返回值 | `download_center.py`（`_run_logged`、`run_parallel`）；`tests/test_download_center.py` | Batch 2 验收通过 | 上述 3 个测试文件（重点核验 `Barrier(3)` 真并发）+ 新增 `_run_logged` 异常写日志返 `3` 单测 | 消除跨线程闭包改外层字典；`ThreadPoolExecutor` 3 线程真并发与异常退出安全；19/19 测试全通过 | **已验收** |
| **Batch 4** | 拆分 `run_parallel()` 职责为 `_run_first_round_parallel`、`_retry_failed_tasks`、`_print_final_summary` | `download_center.py`（`run_parallel` 及 3 个新增内部辅助）；`tests/test_download_center.py` | Batch 3 验收通过 | 上述 3 个测试文件 + 新增 `_retry_failed_tasks` 不修改入参且仅重试失败项单测 | 主线编排清晰、无过细碎函数拆分；21/21 测试全通过 | **已验收** |
| **Batch 5** | 优化 `main()` 流程编排：抽 `_dispatch_menu_choice()`，消除选 `"5"` 时重复调用 `build_commands()`，并**统一处理菜单编号（如 `"0"`/`"5"`）的魔法字符串** | `download_center.py`（`_dispatch_menu_choice`、`main`、菜单常量）；`tests/test_download_center.py` | Batch 4 验收通过 | 上述 3 个测试文件 + 新增选 `"5"` 仅调用 1 次 `build_commands`、单选走 `run_visible`、缺 `.venv` 返 `2` 单测 | 无冗余命令构造与残留菜单编号逻辑魔法字符串；23/23 测试全通过；`docs/FUNCTION_INDEX.md` 与 `FUNCTION_MAP.md` 已刷新 | **已验收** |
| **Batch 5 之后** | **防御性设计与代码简化专项** | `download_center.py`（及视情况扩展至前期识别的高优先级接口） | Batch 1–5 全部验收通过 | 针对边界条件与回归测试验证 | 提升防御性与代码简洁度，不破坏既有契约 | **已规划** |

## 后续顺序与完成条件

1. GPT 结合四项原成果与独立报告逐项整理：接受、待核实、保留分歧及源码依据；核实 Neon 是否已启动修订。
2. Neon 按确认范围修订规范、研究报告、函数地图和分析工具；此项需另行明确任务，本次不修改这些成果或业务代码。
3. GPT/独立审查者复核修订，用户确认最终规范；未闭环不能标记全部验收通过。
4. 提出一个小范围重构方案，说明行为边界和测试方法，由用户确认后实施。
5. 按基线比较新增失败并解释既有失败，记录实际验证及提交状态。

## 本次核实与变更记录

2026-12-10（20261210-01）：扫描当前 outputs 可见文件（排除 .git、.venv、node_modules），未找到既有 PROJECT_PROGRESS.md 或 LEARNING_PROGRESS.md，故初始化。读取原聊天 6b19f7c5-9094-83ec-9fa8-49f7dc7aa2dd 最近 10 轮、REFACTORING_LOG.md、INDEPENDENT_REVIEW.md 关键段，使用 git status/log/diff 核实状态。当前存在大量既有源码与测试改动，包括教学注释删除等，不能将全部 diff 归因于日期修复；原样保留。仅新增两份进度记录，不修改业务代码。项目资料发布状态以本次交付回复的实际核验结果为准。

2026-12-10（20261210-02）：Neon 完整核实 `INDEPENDENT_REVIEW.md` 并完成研究成果与工具闭环修订：重写 `tools/generate_function_map.py` 并通过 5 项针对性 AST 验证（32 模块、748 函数、14/14 漏报嵌套闭包、真实与合成相对导入、零启发式误报键）；拆分生成 `docs/FUNCTION_INDEX.md`（748 行）并瘦身修正 `FUNCTION_MAP.md`；将修订版 `docs/python_function_design_standard.md` 与 `docs/full_project_function_audit.md` 正式迁入项目工作区 `docs/`。全程未修改业务源码与现有业务测试，未执行 Git 提交，ChatGPT 云端资料区副本尚未同步。

2026-12-10（20261210-03）：Hydrogen 完成独立审查意见闭环复核：独立运行 `tools/generate_function_map.py` 至临时目录并核对 `docs/FUNCTION_INDEX.md`（748 条函数索引完全一致、14 个原漏报嵌套函数全部补齐）、`FUNCTION_MAP.md`（32 模块与静态 import 边全覆盖）、`docs/python_function_design_standard.md`（7 类日期口径与边界清晰）及 `docs/full_project_function_audit.md`（A5 移除、P1-2/P1-3 补齐、第 10 项保留双方案）。在 `INDEPENDENT_REVIEW.md` 追加第七节并给出**通过**的最终验收意见；本轮未修改任何业务源码、测试及既有研究成果，未实施重构，未操作 Git，ChatGPT 云端资料区副本仍未同步。

2026-12-10（20261210-04）：确定以 `download_center.py` 作为首个局部重构实践对象，由 Hydrogen 按“命名规范化 → 常量与退出码 → 参数返回值与数据交接 → `run_parallel()` 拆分 → `main()` 编排”形成 5 批可追踪独立实施设计方案（`docs/download_center_refactor_plan.md`），含并发机制升级必要性/兼容性分析及每批目标、依赖、测试与验收条件，并同步纳入 `PROJECT_PROGRESS.md`。本轮仅制定计划，未修改任何业务源码或测试。

2026-12-10（20261210-05）：正式完成并验收结束 Batch 1：用户使用 VS Code F2 与手动修改字符串 Mock 完成 `commands()` → `build_commands()`（含 `tests/test_download_center.py` 与 `tests/test_platform_download_scheduling.py`）；Hydrogen 完成 `environment()` → `build_subprocess_env()` 并通过 3 个关联测试模块共 14/14 用例验证（`Ran 14 tests in 6.214s / OK`），保留全部既有日期修复；随后刷新 `docs/FUNCTION_INDEX.md`（32 模块 / 748 函数）并同步更新 `FUNCTION_MAP.md`、`docs/download_center_refactor_plan.md` 与 `LEARNING_PROGRESS.md`。未进入 Batch 2，未执行 Git 提交。

2026-12-11（20261211-01）：正式完成并验收结束 Batch 2：Hydrogen 实施 `download_center.py` 常量收口（清理 `import sys`、定义 `EXIT_OK`/`EXIT_ENV_NOT_READY`/`EXIT_TASK_FAILED` 及 4 个独立任务名常量并由 `AIR_TASK_LABELS`/`ALL_TASK_LABELS`/`MENU_TASK_LABELS`/`build_commands()` 统一引用，消除 `labels[:3]` 与重复菜单映射），并在 `tests/test_download_center.py` 新增 3 个针对性单测；3 个关联测试模块 17/17 全部通过（`Ran 17 tests in 5.614s / OK`）。用户在 VS Code 中审查 Diff 后将 `download_center.py` 与 `tests/test_download_center.py` 暂存（`git add`，未执行 `git commit`），确认 Batch 2 验收通过。未进入 Batch 3，ChatGPT 云端资料区副本尚未同步。

2026-12-11（20261211-02）：结束 Batch 2 业务源码对照学习（测试编写与 Mock 明确延期），记录两项新增后续任务（Batch 5 统一处理菜单编号魔法字符串；五个 Batch 完成后开展防御性设计与代码简化专项）。进入 Batch 2 正式验收与 Git 版本保存环节，已核对全仓 57 项变更（54 个历史/文档文件 + 3 个 `download_center` 代码/测试文件），待独立检查提交范围后执行 Commit 1 与 Commit 2。

2026-12-11（20261211-03）：完成两次历史/Batch 1-2 Git 提交（`46fbbd7` 标签 `baseline-comments-cleaned`、`bca7a22` 标签 `download-center-batch1-2`）；随后实施并验收 Batch 3：将闭包 `run_logged` 提升为 `_run_logged(label, command, *, log_dir) -> int` 并改用 `ThreadPoolExecutor` 显式回收返回值，在 `tests/test_download_center.py` 新增 2 个 `_run_logged` 单测，3 个关联测试模块 19/19 通过（`Ran 19 tests in 5.982s / OK`）。用户完成并发阻塞顺序学习并确认按当前版本验收提交 Batch 3（标签 `download-center-batch3`），同时将 `run_visible` 与 `_run_logged` 异常处理/认知负担统一纳入“Batch 5 之后防御性设计与代码简化专项”。暂不进入 Batch 4，未执行 `push`。

2026-12-11（20261211-04）：实施并验收 Batch 4：将 `run_parallel()` 拆分为 `_run_first_round_parallel`、`_retry_failed_tasks`、`_print_final_summary`，保留主线编排；在 `tests/test_download_center.py` 新增 2 个 `_retry_failed_tasks` 单测，3 个关联测试模块 21/21 通过（`Ran 21 tests in 5.667s / OK`）。用户完成审查并确认验收提交 Batch 4（标签 `download-center-batch4`）。暂不进入 Batch 5，未执行 `push`。

2026-12-11（20261211-05）：实施并验收 Batch 5：新增 `MENU_EXIT_CHOICE`/`MENU_PARALLEL_CHOICE` 与 `_dispatch_menu_choice()`，消除选 `"5"` 时重复调用 `build_commands()`，并在用户建议下保持 `show_menu()` 纯展示文案直观一致；在 `tests/test_download_center.py` 新增 2 个 `_dispatch_menu_choice` 单测，3 个关联测试模块 23/23 通过（`Ran 23 tests in 5.846s / OK`）；同步刷新 `docs/FUNCTION_INDEX.md`（32 模块 / 752 函数）与 `FUNCTION_MAP.md`。提交并打标签 `download-center-batch5`，未执行 `push`，ChatGPT 云端资料区副本尚未同步。
