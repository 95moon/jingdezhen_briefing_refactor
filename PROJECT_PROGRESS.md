# 项目工程进度

更新时间：2026-12-11（Asia/Shanghai）；记录版本：20261211-09。

## 一、正式位置与维护规则

- **唯一维护来源**：本文件与同目录 `LEARNING_PROGRESS.md` 位于 `jingdezhen_briefing_refactor` 根目录，是项目工程与学习进度的**本地唯一正式原件**；不再要求手动同步 ChatGPT 云端项目资料副本，也不得在其他目录另建可独立维护的同名记录。
- **协作纪律**：每次安排新任务前先读取两份记录，核对当前阶段、前置条件与下一步目标；严格区分“讲解、交付、审查、验收、Git 提交、全量回归验证与真实业务验证”，不把局部测试通过等同于全项目回归通过。

---

## 二、当前工程总览与 Git 里程碑

- **当前分支与版本**：`main` @ `699ea53`（tag: `download-center-batch5`），工作区干净（`git status` 无未提交改动，未执行 `push`）。
- **当前所处节点**：`download_center.py` 局部重构 **Batch 1–5 与阶段 2「防御性设计与代码简化专项」已全部完成、25/25 验证通过并正式验收提交**；按既定收尾计划，**本项目重构至此暂停**，其余全项目待办事项原样保留归档。
- **阶段 1 回归基线**：`300 tests`（265 真实通过 + 1 假通过 + 34 既有缺数据未通过 / 35 条记录，**零新增回归**，详见 `docs/stage1_regression_report_batch5.md`）。
- **关联测试更新**：`download_center.py` 关联 3 个测试文件已从 `23/23` 增至 **`25/25` 全部通过**（阶段 2 新增 `run_visible` 遇 `OSError` 与 `_run_logged` 日志不可打开 2 个单测）。

### Git 里程碑锚点（已核实）

| 提交 | 标签 | 内容摘要 |
| :---: | :--- | :--- |
| `b9b5431` | `v0-baseline` | 初始软件本体迁入（对照原项目 `main@45e32cb`） |
| `cf221fb` | — | 补迁运行期规则模板 `提示词模板/` |
| `a930701` | — | 记录初始化全量测试基线与 Backlog（`REFACTORING_LOG.md`） |
| `46fbbd7` | `baseline-comments-cleaned` | 简化教学注释并归档研究规范、独立审查与导航基线 |
| `bca7a22` | `download-center-batch1-2` | `download_center.py` 日期修复 + Batch 1 命名规范化 + Batch 2 常量收口（17/17） |
| `2e84fd0` | `download-center-batch3` | Batch 3 显式 `_run_logged` 与 `ThreadPoolExecutor`（19/19） |
| `c7406cb` | `download-center-batch4` | Batch 4 `run_parallel()` 三阶段职责拆分（21/21） |
| `699ea53` | `download-center-batch5` | Batch 5 `_dispatch_menu_choice()`、菜单常量与导航索引同步（23/23） |

---

## 三、下一阶段工作计划（调整为“完成阶段 2 及学习验收后暂停重构”）

> **阶段边界**：阶段 1 已确认并归档；接下来只推进 **阶段 2（防御性设计与代码简化专项）+ 对应学习验收**，完成后即**暂停本项目重构**，其余模块重构待办全部保留备查，暂不启动。

### 阶段 1：全项目阶段性回归验证（已确认并 Git 归档）
- **实测结果**（基准 `699ea53`）：`Ran 300 tests in 15.888s / FAILED (failures=4, errors=31)`，13/16 测试文件 100% 通过。
- **对照结论**：较 `a930701` 基线净增 **+10 个新增测试**（全在 `tests/test_download_center.py`，10/10 通过），**0 新增失败、0 恢复通过**；全部 34 个未通过方法（35 条记录）与 1 个假通过均逐条核实为缺失未迁入业务归档/台账/建议库数据，与环境及本轮重构无关。保留历史基线缺少 34 项逐名清单的比较限制，逐用例清单已固化至 `docs/stage1_regression_report_batch5.md`。

### 阶段 2：防御性设计与代码简化专项及相应学习验收（已完成并正式验收）
- **实施范围**（`download_center.py` 与 `tests/test_download_center.py`）：
  1. `run_visible()` 补充 `except OSError` 打印错误并返回 `EXIT_TASK_FAILED`；`_run_logged()` 将 `except Exception` 收窄为 `except OSError` 并分层隔离“打开日志文件”与“启动子进程”，避免日志打不开时二次崩溃（保持各自直接调用 `subprocess.run`，未抽 `_run_subprocess()`）。
  2. 去除 `_run_first_round_parallel`、`_retry_failed_tasks`、`_print_final_summary`、`run_parallel` 中 5 处冗余 `.get(label, EXIT_TASK_FAILED)`，统一改为直接索引 `[label]`。
  3. `run_parallel()` 日志目录时间戳改为 `%Y%m%d_%H%M%S_%f`（保留 `exist_ok=False`）防同秒撞名；修正 `tests/test_download_center.py` 类 docstring 为 `build_commands()` 并新增 2 个异常边界单测。
- **验证与收尾**：关联 3 个测试模块 **`25/25` 全部通过**（`Ran 25 tests in 5.999s / OK`），用户完成逐项原理学习与验收；**本项目重构至此暂停**。

### 暂停后保留的待办事项（暂不启动）
以下全项目审查与学习待办保留在案，待未来决定重启重构时再按收益评估启动：
1. **其他模块高优先级接口修复**（见 `docs/full_project_function_audit.md`）：
   - `city_daily_ledger.py::missing_dates`（L172，`Iterable[str]` 生成器耗尽隐患，13 处引用）；
   - `official_report_cache.py`（L145/L268，未捕获周图/日图校验器抛出的 `RuntimeError` 子类异常导致缓存失效崩溃而非回退）；
   - 4 个 CLI 入口（`login_portal.py:716`、`noise_download.py:997`、`noise_login.py:233`、`download_noise_rate_samples.py:57`）`@platform_locked` 挂在 `main()` 的锁位置缺陷；
   - `generate_daily_charts.py::crop_rendered_pngs`（L2794）日期形参命名误导及 `login_portal.py:571` 零调用死函数清理。
2. **长期学习待补足项**：自动化测试独立编写/断言/Mock、Python 标准库深化与依赖注入（见 `LEARNING_PROGRESS.md`）。

---

## 四、已完成里程碑归档（历史状态，供追溯）

| 里程碑模块 | 状态 | 成果位置与核实依据 |
| :--- | :---: | :--- |
| Phase 0 独立重构环境与测试基线 | **已完成** | `REFACTORING_LOG.md`（独立 `.venv` 与 `chart_runtime/node_modules/`；基线 290 tests / 4 FAIL / 31 ERROR） |
| 全项目 32 模块函数审查与开发规范 | **已验收** | `docs/python_function_design_standard.md`（v2.1）、`docs/full_project_function_audit.md`（v2）、`INDEPENDENT_REVIEW.md`（全部 10 项审查意见闭环，第七节复核通过） |
| 源码导航地图与 AST 索引工具 | **已验收并同步** | `FUNCTION_MAP.md`、`docs/FUNCTION_INDEX.md`（32 模块 / 752 函数）、`tools/generate_function_map.py` |
| `download_center.py` 日期修复 + Batch 1–5 | **全部验收并提交** | 设计方案 `docs/download_center_refactor_plan.md`；Batch 1（命名，14/14）→ Batch 2（常量，17/17）→ Batch 3（`_run_logged` + 线程池，19/19）→ Batch 4（`run_parallel` 拆分，21/21）→ Batch 5（`_dispatch_menu_choice` + 索引同步，23/23）；对应标签 `download-center-batch1-2` 至 `download-center-batch5` |

---

## 五、历史变更日志

- **2026-12-10（20261210-01）**：初始化 `PROJECT_PROGRESS.md` 与 `LEARNING_PROGRESS.md`，核实既有工作区状态与历史 diff。
- **2026-12-10（20261210-02）**：Neon 完成 `INDEPENDENT_REVIEW.md` 全部 10 项意见核实与修订，修正函数统计基线（734 → 748）、重写只读 AST 工具并拆分 `docs/FUNCTION_INDEX.md`，规范与审查报告正式迁入 `docs/`。
- **2026-12-10（20261210-03）**：Hydrogen 完成闭环复核并在 `INDEPENDENT_REVIEW.md` 第七节给出最终验收通过意见。
- **2026-12-10（20261210-04）**：形成 `download_center.py` 五批渐进重构设计方案（`docs/download_center_refactor_plan.md`）。
- **2026-12-10（20261210-05）**：完成并验收 Batch 1（`commands`→`build_commands`、`environment`→`build_subprocess_env`，14/14 通过）。
- **2026-12-11（20261211-01 ~ 20261211-02）**：完成并验收 Batch 2（常量收口、清理 `import sys`，17/17 通过），记录菜单编号常量化与防御性简化后续专项。
- **2026-12-11（20261211-03）**：提交 `baseline-comments-cleaned`（`46fbbd7`）与 `download-center-batch1-2`（`bca7a22`）；完成、验收并提交 Batch 3（`2e84fd0`，19/19 通过）。
- **2026-12-11（20261211-04）**：完成、验收并提交 Batch 4（`c7406cb`，21/21 通过）。
- **2026-12-11（20261211-05）**：完成、验收并提交 Batch 5（`699ea53`，23/23 通过），同步刷新 `docs/FUNCTION_INDEX.md`（752 函数）与 `FUNCTION_MAP.md`。
- **2026-12-11（20261211-06）**：开展阶段性工程与学习进度整理：核对全部既有研究文档与 Git 里程碑，清理过时待办（日期修复未提交、旧 5 步审查流程、云端副本同步要求等），确立本地文件唯一维护规则，并重新编排下一阶段 4 步执行顺序（阶段 1 全项目回归验证 → 阶段 2 防御性设计与代码简化 → 阶段 3 学习能力补足 → 阶段 4 后续模块重构）。本轮未修改业务源码与测试，未执行 Git 提交。
- **2026-12-11（20261211-07）**：完成**阶段 1 全项目回归验证**（基准 `699ea53`）：运行全量 16 个测试文件共 `300 tests`（较 `a930701` 净增 `+10` 个 `test_download_center.py` 用例，10/10 通过），13/16 文件全绿，34 个既有未通过方法（4 FAIL / 31 ERROR）与 1 个假通过均逐条核实为缺少未迁入业务数据/样本，**零新增回归**；已将逐用例清单与历史基线比较限制写入 `docs/stage1_regression_report_batch5.md` 并更新本进度文件。本轮未修改业务源码与测试，未执行真实下载，未提交 Git。
- **2026-12-11（20261211-08）**：用户确认阶段 1 回归验证结果（保留历史基线比较限制），将后续计划调整为“完成阶段 2 防御性设计与代码简化专项及相应学习验收后暂停本项目重构，保留其余模块待办，暂不启动其他模块重构”；并完成 `docs/stage1_regression_report_batch5.md`、`PROJECT_PROGRESS.md`、`LEARNING_PROGRESS.md` 的 Git 归档提交（未执行 `push`）。
- **2026-12-11（20261211-09）**：完成并正式验收**阶段 2：防御性设计与代码简化专项**（`download_center.py` 对称 `except OSError`、`_run_logged` 分层打开日志防二次崩溃、清理 5 处冗余 `.get()`、微秒日志目录时间戳；`tests/test_download_center.py` 修正 docstring 并新增 2 个异常边界单测，关联 3 模块 **25/25 通过**）。提交阶段 2 成果并打标签 `download-center-phase2`（未执行 `push`）；按既定计划，**本项目重构至此暂停**。
