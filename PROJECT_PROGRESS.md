# 项目工程进度

更新时间：2026-12-13（Asia/Shanghai）；记录版本：20261213-11。

## 一、正式位置与维护规则

**两份永久主档（用户确认，2026-12-13）**：本文件与 `LEARNING_PROGRESS.md` 是重构项目唯一持续维护的管理档案，分别承担完整工程发展史和个人学习发展史。不得删除、归档替代、截断历史，或在其他文档另设独立进度、维护规则、验收结论与任务台账。

- 本文件负责工程目标、治理原则、任务规划及调整、设计取舍与原因、实现和验证事实、未解决风险、用户授权与验收、Git 里程碑、历史材料定位。任务发生变化时，更新当前状态并追加有日期的历史记录；不得覆盖过去的真实决定。
- `LEARNING_PROGRESS.md` 负责真实学习过程、知识点状态、源码与测试对照位置、用户反馈、学习障碍、未完成环节和个人确认。不得以工程完成代替学习完成。
- 其他文档均为导航、现行设计参考、业务技术资料或阶段证据，不另行维护与主档竞争的状态和历史。设计或研究文件可按需编写，但其关键结论、决策及验证证据必须先沉淀到对应主档，再在阶段验收后归档。只在主档维护任务状态及长期记录；旧文档与主档不一致时，以最新主档为准。
- 本轮文档治理归档标签：`docs-governance-20261213`。它仅标识文档治理和主档确立，不代表 Batch 3 工程或学习验收，也不改变业务源码基准 `c2cc171`。


- **历史资料定位**：2026-12-13 清理 docs，完整原件保存在项目上一级 `jingdezhen_briefing_refactor_docs_archive_20261213.zip`（[当前文档导航](docs/README.md)）。下方历史记录中的旧 docs 路径按归档内同名路径查找，不再恢复到日常目录。归档已核验 62 个条目；SHA-256：7a1454aa1c83f6ac22c076ff17093f5b90f2db7e08edc5014feb204de6810251。原已跟踪材料也可从 `c2cc171` 及更早 Git 历史恢复。

- **唯一维护来源**：本文件与同目录 `LEARNING_PROGRESS.md` 位于 `jingdezhen_briefing_refactor` 根目录，是项目工程与学习进度的**本地唯一正式原件**；不再要求手动同步 ChatGPT 云端项目资料副本，也不得在其他目录另建可独立维护的同名记录。
- **协作纪律**：每次安排新任务前先读取两份记录，核对当前阶段、前置条件与下一步目标；严格区分“讲解、交付、审查、验收、Git 提交、全量回归验证与真实业务验证”，不把局部测试通过等同于全项目回归通过。

---

## 二、当前工程总览与 Git 里程碑

- **当前业务代码基准**：Batch3R-1 独立提交（提交标题：refactor(weekly): Batch3R-1 unify city snapshot reading）；前一业务基准为 `c2cc171`，直接父提交为 `1781d5d`。当前提交哈希以 git log 为准；工程提交不代表个人学习验收。
- **当前所处节点**：Batch 3 已实施未验收。Batch3R-1 城市材料读取已独立提交（`80f6c8b`）。Batch3R-2 在线准备和离线生成分流已实施并通过关联验证，5 种合成业务载荷与改前一致，8 项既有真实归档缺失用例仍未通过。两批源码学习待集中完成，后续小步待确认。
- **阶段 1 回归基线**：`300 tests`（265 真实通过 + 1 假通过 + 34 既有缺数据未通过 / 35 条记录，**零新增回归**，详见历史归档内原 `docs/stage1_regression_report_batch5.md`）。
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
| `a44936e` | `p1-fixes-batch` | P1-1 至 P1-4 高优防错修复（生成器接口、缓存异常回退、平台锁位置、日期参数语义） |
| `08a526a` | — | Batch 1 缓存完整性与去重 |
| `431a4a7` | — | Batch 2 命名及死代码清理 |
| `c2cc171` | — | Batch 3 周图结构与局部可靠性修复（已提交未验收） |

---

## 三、后续推进路线（设计优先，重新校准）

### 当前工程治理原则（长期有效）

1. **简洁、可读、可维护优先**：从真实用户操作和业务需求推导最朴素的设计；旧函数边界、封装、兼容路径和 A/B 审查编号都不是必须保留的实现。独立维护能力是首要目标，正确业务结果、数据安全及既定契约是底线。
2. **实质性消除复杂性**：优先删除冗余校验、防御、兜底、薄包装、重复状态、无用参数、转换及无消费者的兼容逻辑。新增抽象必须证明独立职责或复用收益，并比较整条调用链的阅读成本；不以函数行数、数量、测试数量为绩效，也不机械内联。
3. **缺陷按业务价值安排**：错误结果、人工值丢失、台账破坏及安全风险必须在相关改动中解决；普通缺陷按设计与学习收益并入专题、明确保留或延期，不为了消化编号堆叠补丁。保留平台锁、文件安全、审计来源、外部材料校验、统计口径等已确认的必要约束，细节见现行设计参考和真实源码；改 JSON 前核实 Python、PowerShell、Node 和测试的消费契约。
4. **每批闭环（2026-12-13 更新，以本条为准）**：核对双主档及真实源码 → AI 完整研究 → 实施前总体设计导读、用户确认范围与关键取舍 → 工程 AI 分步实施、测试及必要审查 → 每个修改小批独立 Git commit、记录工程证据 → 对照真实前后源码和测试集中学习 → 用户确认验收、更新学习及工程主档 → 下一批。
   - 实施前总体设计导读保留：结合必要真实源码、简短业务调用图或改前/拟改结构，让用户先建立大概印象，理解为什么改及改动方向。无需提前逐行学习拟稿或全部语法；主动追问可按需讲解。
   - 用户确认同一批完整范围后，可连续完成该批多个工程小步，不要求每小步都暂停等待源码课程。未经批准的范围扩大、业务口径及安全契约变化仍须先确认。
   - 实施后集中学习是强制环节：按业务调用链一次一个核心问题，说明真实旧设计、修改理由、真实新源码、必要测试与设计取舍。不用拟稿代替源码，不降低讲解深度，不因实施或测试完成自动确认学习或验收。
   - **每次独立修改小批均提交**：正式编号统一使用 Batch3R-1、Batch3R-2、Batch3R-3、Batch3R-4。完成一个小批、通过相应验证及必要审查后单独 commit，提交说明含编号和主题，记录提交哈希、测试及限制；不把未完成或失败修改伪装成完成，不逐文件或逐行碎片化提交，也不混入其他小批的源码。提交是工程存档而非个人学习验收；未完成集中学习不得标记验收或开启下一大批。标签仅按阶段里程碑或用户要求创建。

### 当前路线与设计断点

> **路线调整（2026-12-13）**：首要目标是设计简洁、易读、可由用户独立维护。旧 Batch 4–8 暂缓并待重新编排，原审查编号保留为研究输入。当前优先完成 Batch 3-R 设计、实施与学习验收；Batch 1-R 局部复审另行安排。以 `docs/ai_context/AI_CONTEXT.md` 和 `docs/full_project_modification_plan.md` 的新原则为准，不以缺陷修复数量及机械拆分为成果。

| 顺序 | 目标 `.py` 模块 / 范围 | 核心聚焦点 | 学习主题 | 当前状态 |
| :---: | :--- | :--- | :--- | :---: |
| **1** | `download_center.py` | 命名、常量、`_run_logged`、职责拆分、对称 `OSError` 与 `.get()` 清理 | 命名、常量、职责划分、并发、防御性设计 | **已完成（`4e70a75`）** |
| **2** | `city_daily_ledger.py::missing_dates()` | `Iterable[str]` 在循环内重复遍历导致生成器耗尽的接口隐患 | 参数类型、迭代器与接口契约 | **已完成（P1-1）** |
| **3** | `official_report_cache.py` | 校验失败捕获范围漏掉 `RuntimeError` 子类导致未回退重下 | 异常传播与业务回退机制 | **已完成（P1-2）** |
| **4** | `platform_access_lock.py` 及 4 个 CLI 入口模块（`login_portal.py`、`noise_download.py`、`noise_login.py`、`download_noise_rate_samples.py`） | `@platform_locked` 错挂在 `main()` 入口，并提取 `_acquire_file_lock()` 简化 `platform_access()` | 装饰器、并发锁与资源管理 | **已完成（P1-3）** |
| **5** | `generate_daily_charts.py` | `new_run_directory()` 与 `crop_rendered_pngs()` 形参 `target_date` 改为 `output_date` | 参数语义与业务数据流 | **已完成（P1-4）** |
| **6（Batch 1）** | `official_report_cache.py` | 缓存完整性与去重 | 文件完整性、依赖注入 | **`08a526a` 已提交、原验收保留；1-R 局部复审待安排** |
| **7（Batch 2）** | 名实相符正名与纯零引用死代码清理 | 保留已确认的简化收益 | 命名、死代码与测试锚定遗产 | **`431a4a7` 已提交；主体保留，学习验收不擅自升级** |
| **8（Batch 3-R · 当前）** | `generate_weekly_charts.py` | 实质性简化、调用链、反过度防御、A49 闭环 | 何时拆分/合并、业务连续性、数据交接 | **Batch3R-1 已提交，Batch3R-2 已实施并完成关联验证；两批待集中源码学习和用户验收，其余小步待确认** |
| **后续（Batch 4–8）** | 预测、台账、每日图与噪声等 | 原研究事项按业务设计优先重新排序 | 自主设计及维护 | **暂缓；旧路线为候选清单，待用户确认新方案** |

**Batch 3-R 当前设计要点**：3.1-R 与 3.2-R 研究稿见 `docs/batch3_1_R_design.md`、`docs/batch3_2_R_call_chain.md`。Batch3R-1 已集中城市快照取材，检查只读本期文件，离线生成保留原有同日复用政策。Batch3R-2 已把模式选择集中到入口，在线准备和离线读取共用日期计算与业务统计。16 参数组装层和完成标记的归档自足性留待对应方案确认。A48 已登记站日（含空值）不能被历史补缺覆盖，A51 全段站表一致后统一落盘。保留统计、人工值、审计与输出契约。真实归档及完整回归仍待具备数据后验证。Batch 1-R 局部复审与 Batch 4–8 路线暂缓。

*(注：阶段 2 终态后已补充执行全量回归验证：`Ran 302 tests in 14.861s / FAILED (failures=4, errors=31)`，较阶段 1 基线净增 2 个阶段 2 新增测试并全通过，零新增失败与错误。)*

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
- **2026-12-11（20261211-10）**：补充确认阶段 2 终态全量回归（`Ran 302 tests in 14.861s / 4 failures / 31 errors`，零新增回归）；按用户与顾问共同确认的新安排，**取消“暂停重构”**，继续推进全项目重构，将后续 `.py` 模块路线（第 2 项 `city_daily_ledger.py::missing_dates()` → `official_report_cache.py` → 4 个 CLI 入口 → `generate_daily_charts.py` → `generate_weekly_charts.py`）写入进度表。本轮仅更新进度记录，未修改业务源码。
- **2026-12-12（20261212-01）**：完成、验收并统一归档 **P1 高优防错批（P1-1 ~ P1-4）**：`city_daily_ledger.py::missing_dates()` 固化 `tuple(cities)`（新增生成器单测）、`official_report_cache.py` 补齐 `RuntimeError` 回退契约（新增 2 项回退单测）、4 个 CLI 入口 `@platform_locked` 下沉至 `sync_playwright()`（新增 2 项 `--help` 不抢锁单测）并拆出 `_acquire_file_lock()` 简化 `platform_access()`、`generate_daily_charts.py` 两处 `output_date` 形参修正；6 个关联测试集共 `86 tests` 全部通过（`OK`），打标签 `p1-fixes-batch`（未执行 `push`）。

## 六、独立审查阶段收口摘要

- **基准**：`a44936ef62420d898929182f5bb746b4585a812a`（`main` HEAD / `p1-fixes-batch`）。
- **收口文档**：`docs/cross_audit_final.md` 已对 DS 交叉矩阵做归并校正、对平台锁/官方报表缓存/下载中心做定点裁决，并将 A01–A52 与 B-01–B-22 全量纳入 `docs/full_project_modification_plan.md` 分批处置。
- **执行前置原则**：原三份审查报告与本轮计划均为路线输入，实际实施每个 Batch 前仍须现场复核目标源码、测试及 `.mjs`/`.ps1` 跨语言消费契约，再按“AI 研究 → 总体方案确认 → 工程实施验证 → 集中真实源码对照学习 → 用户验收”推进。

## 七、本次变更记录补充

- **2026-12-12（20261212-02）**：为第三方 API 接续，将最新 A 版报告和 753 项阅读记录从个人 Library 复制到 `docs/`，新增 `docs/ai_context/SESSION_HANDOFF_6.3_ASTRA.md`；核实当前 `main@a44936e`、标签 `p1-fixes-batch`，修正此前仍指向 `699ea53` 的当前版本记录。仅更新文档，未改业务源码/测试，未运行测试，未暂存、提交或推送。
- **2026-12-12（20261212-03 · Batch 0）**：综合 A（`docs/independent_audit_A.md`）、B（`docs/independent_audit_B.md`）、C（`docs/cross_audit_coverage.md`）与收口稿（`docs/cross_audit_final.md`），正式生成并由用户确认 `docs/full_project_modification_plan.md`（Batch 0–8 双主线交替修改计划）；确认 P1 工程验收与平台锁学习已完成，启动 Batch 1（`official_report_cache.py` · A08）设计讲解。本步未修改业务源码与测试，未执行 Git 提交。
- **2026-12-12（20261212-04 · Batch 1 前导读注释补齐）**：应用户要求暂缓 Batch 1 代码修改、待其先读懂后再实施；在 `AI_CONTEXT.md`、`LEARNING_PROGRESS.md`、`full_project_modification_plan.md` 固化“面向初学者的细致讲解硬约束”，并为全项目 32 个生产 `.py` 文件首行补齐 `# 导读：...` 一行中文导读注释（保留原有全部 docstring，32/32 `py_compile` 通过，10 个离线测试集无回归）。
- **2026-12-13（20261213-01 · Batch 1 验收完成）**：完成并正式验收 **Batch 1（`official_report_cache.py`）**：`is_official_xls` 改读头 8 字节（`A19`）、新增 `_copy_verified_file` 在 `register_official_report` 核对 SHA-256 并同目录原子替换防损坏缓存传播（`A08`）、抽出 `_acquire_result` 消除 4 处重复哈希与字典组装（`B-22`），并补齐关键分支与步骤中文注释；在 `tests/test_daily_local_reuse.py::OfficialReportCacheFallbackTests` 新增 4 个边界单测（6/6 通过，关联 10 个离线测试集 70/70 通过，未提交 Git）。同时将“改前/改后完整逻辑对照”与“函数内部分支/步骤中文注释”写入项目规范。
- **2026-12-13（20261213-02 · Batch 2 实施完成）**：完成 **Batch 2（2.1–2.4 四小步）**：`official_report_cache.py::_historical_candidates` 正名为 `_find_historical_candidates`；`forecast_system.py` 完成 `A29` 去假左右分栏与 `A32` `build_same_day_proxy`（新增 2 个测试）；`B-19` 清理 6 处实证零引用死代码（含 `_direct_template_output`、`_set_xml_cell`、`_fill_if_present`、`login_error_is_present`、`DEFAULT_BRIEFING_SETTINGS` 及两处无用 `load_pollution` 导入，保留 6 个测试锚定遗产与真实引用）；`test_bailian_vision.py` 正名为 `bailian_vision.py`、`extract_json_text` → `parse_json_response`；`briefing_launcher.py` 正名 `run_morning_forecast_review`、`run_recap_and_sms`、`prepare_noise_status_for_date`；清理 5 模块过期菜单编号与 `\uXXXX` 转义（`B-15`）并澄清 `A27` 噪声日历脚本指向。7 个离线关联测试集 79/79 通过（`OK`）。

- **2026-12-13（20261213-03 · 设计优先治理调整）**：根据用户阅读周图源码的反馈，确立简洁设计、业务阅读连续性及独立维护优先。GPT 独立复核发现 Batch 1 重复测试及同路径覆盖不足、Batch 3 A49 仍可绕过损坏快照；Batch 2 主体保留。Batch 3.1-R 已形成只读设计稿，3.2-R 进一步审查薄包装和调用链，尚未实施。暂缓 Batch 4–8，保留研究编号供重新排序。本轮仅同步治理与进度文件，未修改业务源码、未运行新测试、未提交 Git；不改变此前个人学习验收事实。

- **2026-12-13（20261213-04 · 文档清理）**：确认 3.1-R、3.2-R 设计稿存在并收录至当前 docs。清理 46 份旧资料，保留完整原件于项目外 ZIP，瘦身现行计划并统一导航；原审查编号和证据未丢弃。当前仍为 Batch 3-R 设计复审与用户确认阶段，未实施返修或完成学习验收。

- **2026-12-13（20261213-05 · 永久主档与文档治理归档）**：用户明确工程进度、个人学习进度为两份主要维护文档，持续保留完整项目历史；治理原则、计划调整、工程与学习事实分别沉淀到对应主档，其他文档仅为按需查阅的证据和参考。本轮在此前 57→13 份文档整理基础上确立此规则，并归档文档治理里程碑（标签 `docs-governance-20261213`）。归档 ZIP 已核验，清理前原件可恢复；未修改业务源码或测试，未执行新业务回归，不推送远端；Batch 3-R 仍待设计讨论、用户确认、实施及真实源码学习验收。

- **2026-12-13（20261213-07 · 协作流程调整）**：用户反馈修改前后分别逐行学习效率过低，确认改为 AI 先研究、用户确认总体方案与关键取舍、工程 AI 实施验证、随后集中真实源码学习及用户验收。取消实施前强制逐行教学，不取消方案确认、实施后学习或验收。已授权 3-R1，Codex 具体修改与测试待核实；其余小步仍需确认实施范围，不将本次流程调整当作整批验收或新增授权。本次仅更新治理文档，保留其他正在进行的修改，不提交 Git。

- **2026-12-13（20261213-08 · 小批提交与设计导读）**：用户确认返修小批正式编号采用 Batch3R-1 等，每次独立修改完成并验证后均应单独 Git commit，不等到全部学习完成才存档。实施前保留简短总体设计教学，让用户形成大概印象并确认关键取舍；实施后再集中讲真实前后代码。工程提交不等于学习验收。当前 Batch3R-1 仍待核实工程交付；本次仅更新规则，不替 Codex 提交正在修改的代码，不推送。

- **2026-12-13（20261213-09 · Batch3R-1 实施）**：按本批授权合并城市快照选择、读取及日期转换，删除选择器和两个转发入口。Git 基准 `main@1781d5d`，目标业务源码与 `c2cc171` 一致。检查与离线生成共同使用有效值、来源层两级快照规则，两份快照都不存在才查官方 Excel。保留类型与人工值标记的一致性、日期范围和周排名所需 PM2.5 校验。检查只读本期文件，离线沿用同日旧 Excel 复用政策。源码见 `generate_weekly_charts.py` L1642–1706、L1763–1812、L2453–2499，测试见 `tests/test_weekly_charts.py` L377–496、L1442–1574。周图套件改前 42 项中 34 项通过，改后 44 项中 36 项通过，同样的 8 项因真实归档缺失未通过（1 失败、7 错误）。三个正常场景的合成 `download_payload` 完整 JSON 与业务基准一致（各 22 个顶层字段）。使用合成快照与 Excel 行，其他业务材料隔离替代。未执行真实下载、WPS 或真实归档回归。本次按任务要求未提交或打标签，等待用户进行源码对照学习并确认验收。

- **2026-12-13（20261213-10 · Batch3R-1 Git 归档）**：按用户要求，将本批源码、测试及配套主档、语法库、治理规则一并独立提交，提交标题为 `refactor(weekly): Batch3R-1 unify city snapshot reading`。采用 Codex 已记录的关联验证结果，本次仅核对提交范围和 Git 差异，不重复运行测试；不创建标签、不推送，不标记学习验收。提交可通过标题在 Git 历史中唯一定位（提交自身哈希不写入自身内容）。

- **2026-12-13（20261213-11 · Batch3R-2 实施与验证）**：基于 `main@80f6c8b`，由 `main()` 一次选定样例、离线归档或在线准备。移除 `existing_only` 和 `action_word`，离线 `load_prepared_week()` 不接收平台状态或浏览器参数，沿用同日复用及 Batch3R-1 快照阻断；归档仍可复制同日旧站单，取消无用途的离线站单解析与传递。在线负责下载、台账和人工值，保留共用的日期、噪声归档查找、解析、统计组装及现有完成/失败标记。源码见 `generate_weekly_charts.py` L304–322、L2288–2441、L2649–2793，入口测试见 `tests/test_weekly_charts.py` L1060–1161、L1617 起。周图、简报、平台调度关联测试改前 72 项、64 项通过，改后 74 项、66 项通过；同样的 8 项因缺真实归档未通过（1 失败、7 错误）。在线缓存完整、噪声补下载和离线有效值、来源层、Excel 五种合成场景的完整业务 JSON 与基准一致，各 22 个顶层字段。测试拦截平台和台账写入并核验临时台账字节一致；未执行真实下载、真实归档回归或 Excel/WPS 导出。独立工程提交标题为 `refactor(weekly): Batch3R-2 split online preparation and offline loading`，不打标签、不推送。等待集中真实源码学习及用户验收。
