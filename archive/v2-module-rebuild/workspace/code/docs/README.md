# 项目文档导航

这里是项目资料的统一入口。[返回项目首页](../README.md) · **[查看开发修改日志](CHANGELOG.md)**

不熟悉代码时，先看下方入门说明；日常使用看首页和目录说明，需要深入再看技术资料。历史报告只用于追溯，不作为当前使用指南。

## 先读哪些

| 文档 | 内容及适用场景 |
|---|---|
| [从零看懂项目与精简工作流](guides/从零看懂项目与精简工作流.md) | 面向不熟悉代码的使用者：材料生成流程、已核实的模块依赖、精简候选及后续协作步骤 |
| [项目首页](../README.md) | 首次安装、日常启动、菜单和成果位置 |
| [项目目录说明](guides/项目目录说明.md) | 文件夹用途、哪些可以运行、哪些数据不能随意删除 |
| [开发修改日志](CHANGELOG.md) | 本次和历次开发改了什么、为什么改、验证和影响；最新记录置顶 |
| [维护工具说明](../tools/README.md) | 登录、下载、调试、重训、打包及测试的统一入口 |

## 使用与技术说明：guides/

| 文档 | 内容及适用场景 |
|---|---|
| [完整技术说明](guides/完整技术说明.md) | 业务流程、模块、运行环境及维护细节 |
| [数据下载与统计口径](guides/项目数据下载与统计口径说明.md) | 数据从哪里来，日值、小时值及审核/原始口径的说明 |
| [技术路线与程序员协作](guides/项目技术路线与程序员协作说明.md) | 给接手开发人员了解系统和协作方式 |
| [技术路线思维导图](guides/项目技术路线思维导图.md) | 以层级结构快速浏览技术路线 |
| [精简版使用说明](guides/每日简报图表精简版说明.md) | 精简EXE的功能及运行条件 |
| [待办问题](guides/待办问题.md) | 遗留事项记录；需结合当前代码和开发日志确认是否仍未解决 |

## 维护上下文：ai_context/

面向维护人员或接手项目的AI工具；与当前代码配合阅读，历史内容不能代替代码核实。

| 文档 | 用途 |
|---|---|
| [AI上下文入口](ai_context/AI_CONTEXT.md) | 首先阅读的项目背景、业务和入口概览 |
| [项目概览](ai_context/PROJECT_OVERVIEW.md) | 项目目标、范围及边界 |
| [项目结构](ai_context/PROJECT_STRUCTURE.md) | 源码模块和调用关系 |
| [技术栈](ai_context/TECH_STACK.md) | 语言、依赖、运行组件和测试方式 |
| [功能模块](ai_context/FUNCTION_MODULES.md) | 各业务功能的实现位置 |
| [业务规则](ai_context/BUSINESS_RULES.md) | 修改时需要遵守的统计与业务约束 |
| [数据流](ai_context/DATA_FLOW.md) | 下载、台账、预测及出图之间的数据传递 |
| [修改指南](ai_context/MODIFICATION_GUIDE.md) | 修改某功能应看哪些文件，以及开发后如何记录日志 |
| [当前状态记录](ai_context/CURRENT_STATUS.md) | 已记录的功能状态和限制；结合最新开发日志核实 |

## 历史与验证资料：history/

| 文档 | 用途 |
|---|---|
| [历史报告说明](history/README.md) | 如何理解阶段报告和旧路径 |
| [本次项目整理记录](history/项目整理记录_2026-10-25.md) | 新旧入口对照、目录迁移、测试结果和提交方法 |
| [旧离线测试记录（2026-08-25）](history/离线测试记录_2026-08-25.md) | 当时的验收记录，不能代表今天的测试结果 |
| [日周数据流审计](history/DAILY_WEEKLY_DATAFLOW_AUDIT.md) | 当时的数据流分析 |
| [平台调度报告](history/PLATFORM_DOWNLOAD_SCHEDULING_REPORT.md) | 当时的下载调度结果 |
| [Stage1报告](history/STAGE1_LOCAL_DATA_REUSE_REPORT.md) / [进度](history/STAGE1_LOCAL_DATA_REUSE_PROGRESS.md) | 本地数据复用阶段记录 |
| [Stage2报告](history/STAGE2_DAILY_LEDGER_ONLY_REPORT.md) / [进度](history/STAGE2_DAILY_LEDGER_ONLY_PROGRESS.md) | 日值台账阶段记录 |
| [Stage3报告](history/STAGE3_STATION_HOURLY_MANUAL_QC_REPORT.md) | 站点小时人工质控阶段记录 |
| [Stage4报告](history/STAGE4_WEEKLY_LOCAL_REUSE_REPORT.md) | 周报本地复用阶段记录 |
| [Stage5前置审计](history/STAGE5_DOWNLOAD_SCHEDULING_AUDIT.md) | 下载编排前置分析，不代表其中所有建议均已实施 |

## 展示资料：presentations/

- [项目技术介绍PPT](presentations/项目技术介绍.pptx)：用于演示和对外介绍。
- 逐页预览：[1](presentations/slides/slide-1.png)、[2](presentations/slides/slide-2.png)、[3](presentations/slides/slide-3.png)、[4](presentations/slides/slide-4.png)、[5](presentations/slides/slide-5.png)、[6](presentations/slides/slide-6.png)、[7](presentations/slides/slide-7.png)、[8](presentations/slides/slide-8.png)。

## 为什么这些文件仍在其他位置

| 文件/目录 | 用途和保留原因 |
|---|---|
| [requirements.txt](../requirements.txt) | Python运行依赖清单，安装脚本按根目录路径读取 |
| [requirements-jupyter.txt](../requirements-jupyter.txt) | 运行依赖加Jupyter调试工具；安装配置，不是普通说明材料 |
| [提示词模板说明](../提示词模板/README.txt) | 预测程序实际读取的提示词资源，保留原路径 |
| [测试说明](../tests/README.md) | 测试命令及本机数据依赖；与测试代码放在一起 |
| [噪声模块说明](../noise_briefing/README.md) | 紧邻噪声模块的使用补充 |
| [历史初始化脚本说明](../tools/legacy/README.md) | 原电脑初始化脚本的适用边界 |
| templates/ | 程序使用的Word/Excel模板，属于运行资源 |
| private/、各台账及成果目录 | 本机凭据和业务数据，不属于文档，不纳入本次移动 |

## 以后如何维护文档

新增当前说明放入 `guides/`，展示材料放入 `presentations/`，带日期的阶段或验收快照放入 `history/`；每份新增文档同步在本页登记用途。

每次开发更新 `CHANGELOG.md`，说明改动、验证及兼容影响。项目首页保持简短，继续链接本导航和开发日志，避免重复复制多套说明。
