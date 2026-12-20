# 景德镇简报系统重构设计参考（2026-12-13）

> 当前阶段为 V1.0，工程推进与个人学习分别记录。实时状态见工程主档。
> 依据：A/B/C 独立审查及 [综合收口稿](cross_audit_final.md)；旧详细方案、74 项编号追踪矩阵及完整原始报告已收入项目上一级的本地文档归档 ZIP（见 [文档导航](README.md)），不再作为直接执行指令。
> 本文件是本阶段设计及安全边界参考，不独立维护当前任务、进度或历史。最新治理、路线、决策及工程记录以 [PROJECT_PROGRESS.md](../PROJECT_PROGRESS.md) 为准；个人学习以 [LEARNING_PROGRESS.md](../LEARNING_PROGRESS.md) 为准。

---

## 一、总体原则与防偏航红线

1. **设计简洁性、阅读连续性与独立维护能力优先；可靠性为必要底线**：
   - 以 `docs/ai_context/AI_CONTEXT.md` 的“重构最高指导原则”为准，不再以可靠性批次与设计批次机械交替、逐个消化 A/B 编号作为执行主线。
   - 每批从业务需求推导最简可行实现，重审函数、包装层、状态、参数、防御、兜底及历史兼容的存在必要性。说明实际删除的逻辑和保留必要复杂性的理由。
   - 不预设拆分、公共层、数据类、异常封装为正确答案；同时避免为减少调用层数重新制造难读的巨型函数。对照整个调用链，而非仅看主函数行数。
   - 对错误业务结果、正式数据破坏、人工值丢失、发布或安全风险，仍须在相关修改中优先解决；普通缺陷按设计及学习收益并入专题、延期或明确保留，不为编号叠加补丁。
   - 原报告及归档中的旧方案是可追溯研究输入。实施范围、顺序及具体设计可重新裁决；保留编号处置记录，不把延期当作完成。
2. **每批小步闭环，不跨十几个文件大改**：
   - 每个 Batch 聚焦 1 个模块或 1 条明确业务边界，对应 1 个清晰的学习主题。
   - **进入每批实施前必须现场重读该批真实源码与测试**（不把报告里的静态判断直接当已核实）。
3. **跨语言契约硬门禁**：
   - 凡改动任何台账 JSON 或中间载荷字段（`city_daily_ledger.json`、`station_hourly_ledger.json`、`出图数据.json`、`每周图表数据台账.json` 等），**修改前必须先全仓检索 `chart_runtime/*.mjs`、`chart_runtime/*.ps1`、`noise_briefing/*.ps1` 及全部测试**，确认字段名与兼容键（如 `heatmap_value` / `raw_numeric`）不被破坏。
4. **反过度简化与形式主义红线**：
   - **禁止**把机械改名（如批量把 `parse_` 改成 `read_`）或单次使用的全大写常量堆砌（`B-21` 教训）当作目标。
   - **必须保留以下必要复杂设计与业务裁决**，不得为“代码更短”而削弱：
     1. `platform_access_lock.py` 的本地 `RLock` + 跨进程 OS 文件锁 + `except BaseException: handle.close()`（`A01` 锁深度暂保留现状，不主动重动刚验收的 P1 模块）。
     2. `noise_briefing/noise_generate.py` 的 Windows 精确 Excel 进程清理（`protected_excel_pids` + `runtime_token` + `powershell_pid` + `QueryFullProcessImageNameW`）。
     3. `forecast_system.py` 的建模数据隔离（Weather.com 叙事与 Open-Meteo 数值分命名空间、当日代理不入训练 CSV、留出集门控、不可覆盖 `save_immutable_issue`）。
     4. `station_hourly_ledger.py` 的原始层/人工质控层分离与 `change_history` 审计轨迹。
     5. `generate_daily_charts.py` / `generate_briefing.py` 的 `Decimal` 差异化修约（**`A34` 明确保留**：`ROUND_HALF_UP` vs `ROUND_HALF_EVEN` 不得合并）与 MAD“只提示不自动删数”质控。
     6. `login_portal.py` 的双模型验证码共识、提交前 SHA-256 校验、密码脱敏与会话原子保存。
     7. 视觉/大模型 API 安全护栏（HTTPS 白名单、`allow_redirects=False`、API Key 脱敏）。
     8. `noise_briefing/noise_menu.py` 的 Windows DPAPI 凭据加密。
     9. `organize_daily_archives.py` 的默认 dry-run + 冲突预检。
     10. 导出文件魔数识别（BIFF8 `D0CF11E0A1B11AE1` / OOXML `PK`）与 `daily_ledger_only.py` 一次性汇总全部缺项。
     11. `download_center.py` 保持当前 `EXIT_TASK_FAILED` 返回契约与 `first_results` 副本（`B-21` 仅在日后顺手时细化错误文案，不重开重构）。

---

## 二、V1.0 工程闭环与个人学习

1. **批前核对**：读取 `PROJECT_PROGRESS.md` 与 `LEARNING_PROGRESS.md`，复核目标文件当前 Git 源码。
2. **设计、实施与验证**：工程 AI 在授权范围内复核真实调用链、输入和输出，优先采用直接可维护的设计，补齐必要的边界测试与关键步骤中文注释，执行关联测试、全量回归及审查。业务口径、科学模型、安全或任务范围的实质性变化须请用户裁定。
3. **工程收口**：按授权的批次粒度统一提交，工程主档记载实现、回归、限制及里程碑。个人学习独立推进，已有学习断点不因工程完成而升级，也无需逐批等待个人验收。
4. **V2.0 开始条件**：V1.0 全部完成并冻结之后，建立 V2.0 独立分支，以用户主导模块化设计和开发实践为主要学习任务。

---

## 三、分批执行路线总览（Batch 0 ~ Batch 8）

### 当前执行安排

| 阶段 | 当前裁决 | 下一步 |
|---|---|---|
| Batch 1 / 1-R | `08a526a` 主体保留；完成重复测试去重、真实同路径、缓存及索引完整性复审 | 回归和候选冻结结论见工程主档 |
| Batch 2 | `431a4a7` 逐项复审，与后续增强及 Extra 相容 | 六个测试锚定的历史接口等待实际退役依据 |
| Batch 3 / Batch3R | 历史基准 `batch3-weekly-charts`；最终收口另补四站快照校验与日均台账事务 | 个人 R1 学习断点见学习主档 |
| Batch 4 | 预测可靠性专题，处理 A41、A42、A40、A38、B-04、B-06、B-09 | 具体设计、工程验证与里程碑见工程主档 |
| Batch 5 | 科学特征与气象处理，复核 A43、A03、A44、A45、A14、B-15 | 可独立完成的修复已验证，现役特征定义迁移须经用户裁定。模型对照和限制见工程主档 |
| Batch 6A / 6B | 城市台账规则、人工确认及公共工具已实施 | 工程主档记录原审查编号、并发验证、真实 Node 往返和回归限制 |
| Batch 7 | 预测期次比较、回测口径、大模型请求与局部流程收口 | 工程主档记录样本有效性、现役模型对照和验证限制 |
| Batch 8 | 每日图、人工覆盖、噪声和归档收口 | 工程主档记录各项处置、验证边界和待裁定事项 |

后续路线重审重点：

- 预测 Batch 4、5、7：按历史输入、天气输入、预测计算、发布及核验的真实流程重审；先寻找可取消的包装与状态，再整合对应缺陷；保留科学特征、模型版本、缺测与正式发布约束。
- 台账及公共工具 Batch 6：确认真实重复规则和消费者；不预设 SSOT、新公共模块或参数对象必然有收益，优先用直接接口消除重复。
- 每日图表、噪声及归档 Batch 8：按业务入口重审下载、解析、补数、计算、出图及历史兼容，区分必要边界与可取消负担。
- 每个候选任务重新标注“删除/简化/必要修复/保留/延期”，写出原设计、拟简化方案、影响及验证证据；不删原 A/B 编号和出处。

### Batch 4–6 与历史材料

- [Batch 3 实码审计与验收清单](batch3_design_audit_and_checklist.md)
- [Batch 3.1-R 只读设计](batch3_1_R_design.md)
- [Batch 3.2-R 调用链与设计简洁性研究](batch3_2_R_call_chain.md)

Batch 4–6 原始研究方案保存在项目上一级文档归档 ZIP 的 `docs/full_project_modification_plan.md`，可与同一归档内的 `docs/independent_audit_A.md`、`docs/independent_audit_B.md` 对照。工程判断以现行源码与数据契约为准。

---

## 四、后续工作边界

已完成 V1.0 最终工程收口，并形成[质量审查证据](v1_final_engineering_review.md)。V1.0 正式冻结及 V2.0 分支等项目所有者确认。现役模型的新特征定义、重训与切换须由用户裁定。后续以工程主档的最新安排为准，个人学习继续独立记录。
