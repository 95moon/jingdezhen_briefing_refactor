# 当前项目文档

**当前：Batch 3-R 周图设计讨论，尚未确认实施。** 日常只需要按下面顺序阅读，不要求一次读完所有资料。

## 当前任务

1. [工程主档](../PROJECT_PROGRESS.md) · [个人学习主档](../LEARNING_PROGRESS.md)（唯一持续维护的管理档案）
2. [AI 指导入口](ai_context/AI_CONTEXT.md)（遵守两份主档中的最新规则）
3. [当前重构计划](full_project_modification_plan.md)
4. [Batch 3.2-R 调用链研究](batch3_2_R_call_chain.md)（优先第 1、2、8 节）；需要原设计证据时再看 [3.1-R 设计稿](batch3_1_R_design.md) 和 [Batch 3 审计清单](batch3_design_audit_and_checklist.md)。

## 按需查阅

- [业务规则](ai_context/BUSINESS_RULES.md)、[数据流](ai_context/DATA_FLOW.md)、[修改导航](ai_context/MODIFICATION_GUIDE.md)：修改相关业务时按需查。
- [Python 函数设计规范](python_function_design_standard.md)、[Python 语法库](guides/Python语法库.md)：源码学习时查阅；具体设计服从 AI_CONTEXT 的最高原则。
- [函数索引](FUNCTION_INDEX.md)（按本轮可读性优化后的源码生成；源文件变更后用 `tools/generate_function_map.py` 刷新）、[早期架构与调用分析](../FUNCTION_MAP.md)。
- [独立审查综合收口稿](cross_audit_final.md)：后续任务重审依据，旧路线不作为执行指令。
- [项目使用首页](../README.md)、[维护工具](../tools/README.md)。

## 历史归档

旧审查原件、历史日志、阶段报告、过时交接稿、重复指南、PPT 及原完整修改计划已全部保存到项目上一级的本地 ZIP：[文档归档（2026-12-13）](../../jingdezhen_briefing_refactor_docs_archive_20261213.zip)。ZIP 保留清理前完整 docs 树及有关管理文件原件，包含全部 74 项审查编号和对应证据；旧文档中的原始路径可按 ZIP 内同名路径查找。Git 历史也保留原先已跟踪的文档。

以后工程治理、任务安排、设计裁决、实施验证、Git 里程碑及历史只持续维护于 [工程主档](../PROJECT_PROGRESS.md)；学习过程、反馈与验收只持续维护于 [个人学习主档](../LEARNING_PROGRESS.md)。两份主档永久保留，其他文档只作参考或阶段证据，不能另行维护独立状态。阶段验收后先沉淀关键结论到主档，再归档过程稿。
