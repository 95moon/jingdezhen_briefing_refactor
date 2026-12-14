# 项目重构试验目录

2026-10-29 Git状态更新：已按用户授权将workspace/code接续原Gitee历史，提交并推送codex/refactor分支，提交2233610。旧main和学习修改不动。见[GITEE_BRANCH.md](GITEE_BRANCH.md)，后续Git命令使用workspace/code；本试验根目录仍未初始化Git。

目录分工更新：当前项目继续用于AI重构；用户指定原来的jingdezhen_briefing_login为旧代码学习和练习项目，两个Codex项目的路径已经分别设置。此前额外建立的jingdezhen_learning闲置保留，不作为学习入口。见[PROJECT_ROLES.md](PROJECT_ROLES.md)。后续重构代码仍只在本目录workspace/code中修改，不自动同步到学习项目。

2026-10-29第八批进度：一次完成数字/日期规则、完整小时解析、预测临时小时状态三项分离，最终185项对照及10个纯模块导入检查通过。整体粗估约15%，仍未完整运行旧入口、出图或模型。见[BATCH08_RECORD.md](BATCH08_RECORD.md)与[PROGRESS.md](PROGRESS.md)。

2026-10-29第七批进度：年、月同期剔沙报表解析已并入既有解析模块；修改前后112项对照通过，同次归档11市同期参考值匹配。新增本目录专用AGENTS.md明确重构范围，旧学习项目不改。见[BATCH07_RECORD.md](BATCH07_RECORD.md)。

2026-10-28第六批进度：已分离大气污染物报表解析，保留旧入口；修改前后87项检查及两份报表解析对照通过。学习项目及现有计算模块保持不变，完整业务仍不运行。见[BATCH06_RECORD.md](BATCH06_RECORD.md)。

2026-10-28第五批进度：单日城市数据整理已并入已有城市对比模块，18项单日检查和18项周统计检查通过。整个项目粗估约10%，见[PROGRESS.md](PROGRESS.md)；本批证据见[BATCH05_RECORD.md](BATCH05_RECORD.md)。百分比是范围估算，不按批次数或测试数计算。

2026-10-28第四批进度：已分离每日五图的城市年/月累计计算，修改前后27项对照通过；日值快照来自同日周图另一运行，完整五图和全年历史累计仍未重放。见[BATCH04_RECORD.md](BATCH04_RECORD.md)。

2026-10-28第三批进度：试验副本已首次拆分“城市对比计算”，修改前、后18项对照均通过，正式项目仍不变。见[BATCH03_RECORD.md](BATCH03_RECORD.md)。旧菜单仍不能直接运行。下方早期状态按各批记录的时间理解。

2026-10-28最新进度：第二批已新增固定离线检查工具，32项限制检查通过，旧业务程序仍不运行。见[BATCH02_RECORD.md](BATCH02_RECORD.md)和[safety/README.md](safety/README.md)。第一批备份及历史记录保留。

以下保留第一批的备份说明；第三、四批已开始拆分选定的纯计算。原项目及用户修改保留，试验副本的完整业务入口仍不运行。

- 实际执行与未完成事项：[BATCH01_RECORD.md](BATCH01_RECORD.md)。
- 本次复制的授权范围：[COPY_APPROVAL.md](COPY_APPROVAL.md)。
- 恢复位置和步骤：[RECOVERY.md](RECOVERY.md)。
- 最新核验结果：[records/approved-verification.json](records/approved-verification.json)。

## 文件放在哪里

| 位置 | 内容 |
| --- | --- |
| snapshot/current-source-and-edited-docs.zip | 82个源码、测试、入口及依赖清单文件，另有5份当前文档 |
| snapshot/approved-forecast-source.zip | 预测源码原文件；含服务密钥常量，仅限本机保管 |
| snapshot/approved-business-materials.zip | 117份获准业务材料，共26,847,655字节（未压缩） |
| workspace/code | 83个源码等文件和5份文档，共88项 |
| workspace/data | 系统台账、3个模板、两次历史运行样例，共61项 |
| workspace/manual | 3个年度Excel和1份人工修正JSON |
| workspace/cache | 52份现有官方缓存及索引 |
| recovery-check/20261028-approved-copy | 实际从三个ZIP还原的205个文件，已逐项核对内容 |

workspace/private、models、logs仍为空。workspace/outputs现在仅有离线检查记录和无业务内容的测试文件，未生成新业务成果。未复制登录文件、Python/Node安装环境、预测模型或全部历史归档。整个试验目录只允许当前Windows用户和SYSTEM访问；ZIP没有另行加密，不得公开或提交。

## 为什么现在还不能运行副本

17份复制的JSON中仍有3,305条绝对路径记录，样例指向旧C盘项目位置。没有改写这些记录，也没有打开它们指向的文件。仅凭这些字符串，不能判断运行时一定会使用哪条路径；目前也未验证所有读写位置。新目录不会自动让旧代码改用试验数据。

因此，不能直接双击workspace/code中的启动文件，也不能运行其中的业务入口或整套项目测试。下一批需要先限制所有读写位置，再建立离线比较办法。

records/baseline.json和records/verification.json保留的是批准复制之前的历史状态；本批最新结果以records/approved-verification.json为准。Test-Phase0Isolation.ps1针对旧的空目录状态，现已不适用，不要重跑。Verify-ApprovedBackup.ps1已完成恢复核验并生成结果文件；直接重复运行会因目标已存在而拒绝覆盖。
