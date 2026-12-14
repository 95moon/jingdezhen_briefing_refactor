# 试验目录修改记录

此日志记录仓库外试验副本和辅助工具的改动，未修改正式项目的docs/CHANGELOG.md或备份中的旧文档。

## 2026-10-29：按用户授权推送Gitee独立重构分支

- 在workspace/code新建独立Git元数据，接续原仓库main历史；提交2233610并推送codex/refactor，远端提交号一致、main保持6c0b772。未修改旧学习项目的分支或工作区。
- 提交32个新增/修改文件、零删除。原仓库未物理复制的71个文件保留原索引blob，设置skip-worktree；没有额外复制业务材料或把缺文件记作删除。排除仅行尾差异，源文件字节不因此改写。
- 预测源码中的已识别密钥改从WEATHER_DAILY_API_KEY环境变量读取，仅增加os导入和配置表达式；原历史及受限备份不重写。语法59项、配置表达式2项、已知值及启发式凭据扫描、待提交清单检查通过，无真实服务验证。
- 新增REFACTOR_STATUS.md、源码AGENTS.md与docs/refactor文本记录，修正源码日志链接；根目录记录GITEE_BRANCH.md和records/gitee-*.json。本次远端写入仅为新分支，不自动授权未来推送或合并。

## 2026-10-29：第八批，数字日期、小时解析与临时状态成组推进

- 按用户要求扩大单轮范围：修改重构副本generate_briefing.py与generate_daily_charts.py，新增value_parsing.py、hourly_reports.py、hourly_statistics.py三个职责模块，保留原接口和数值、时间窗、错误及质控时序。
- 原183项基线通过；迁移后同组通过，另两项质控检查直接对照恢复源码，最终185项通过。正常导入10个纯模块/包通过；旧完整业务不运行。补充测试工具依赖和新增用例对照方式，历史基线、失败记录不覆盖。
- 新记录BATCH08_RECORD.md；代码、文档及证据哈希见records/batch08-*.json。学习目录与旧备份不改，不提交、推送或切换运行入口。
- 更新AGENTS.md为成组推进，整体进度人工粗估约15%，不把检查数量当完成比例；真实平台、Office出图和模型验收尚未做。

## 2026-10-29：第七批，年/月同期剔沙表解析

- 修改重构副本generate_daily_charts.py和已有report_parsing.py，保留两个原函数入口，迁出合并表头补齐和同期表解析主体。现有城市日表解析及业务计算不变。
- 新增run_dust_report_checks.py，复用已审查旧函数和第六批检查组；112项修改前后对照通过，年/月同次归档11市参考值匹配；全表解析结果及两份额外历史报表解析一致。
- 共享提取器只增加两个本批审查过的函数名，未放宽读写或网络/进程限制。现有xlrd仅用于读取副本，无完整业务/Office/平台执行。
- 根据用户明确纠正，在本重构根目录添加专用AGENTS.md，不再把旧学习目录规则误用为模式切换。同步源码日志、数据输入说明、交接和进度；本批证据见BATCH07_RECORD.md及records/batch07-final-verification.json。
- 学习项目、备份、恢复件不改，不Git提交或推送，局部通过不代表完整业务验收。

## 2026-10-28：第六批，分离大气污染物报表解析

- 新增data_sources/air_pollutants/report_parsing.py及两个包入口，原五图文件保留normalize_text、_find_header_row、_column_index、parse_city_daily转调；不改已有计算模块和文件读取实现。
- 新增run_report_parser_checks.py，修改前后各87项检查通过，另有两份归档的完整解析对照；补充原提取器中经过本次审查的允许函数名称，文件/网络/进程限制不变。
- 保留后文件整条覆盖（包括空值）、城市识别、前20行查表头、首列匹配及原错误。周图仍经原入口调用，不声称已消除全部耦合。
- 同步源码目录日志与说明、本目录进度和交接文档。学习项目、备份和恢复件核验见records/batch06-final-verification.json；未跑整套业务、真实平台、训练、提交或推送。

## 2026-10-28：第五批，单日城市对比整理及周统计复核

- 修改重构副本generate_daily_charts.py和已有city_comparison.py，保留build_daily_rows转调，新增build_daily_city_rows；不新建业务模块，不改学习项目。
- 新增run_daily_city_checks.py，沿用已审查解析函数读取同次归档XLS。修改前后各18项单日对照和18项周统计检查通过，原周计算及其他五图语句结构不变。共享提取器仅增加本次审查所需的允许调用名称。
- 同步源码目录docs/CHANGELOG.md及business/README.md；新增PROGRESS.md区分已完成范围和剩余工作，整体约10%为粗估，不作为验收结果。
- 未联网、出图、训练、运行整套测试、提交或推送。证据见BATCH05_RECORD.md、records/batch05-final-verification.json。

## 2026-10-28：第四批，分离每日五图累计计算

- 仅改重构副本generate_daily_charts.py，新增business/air_quality/accumulation.py；保留年/月累计入口和四个数值辅助函数转调，统计口径不变。同步重构副本的docs/CHANGELOG.md和business/README.md。
- 新增safety/run_accumulation_checks.py，使用已审查的旧纯函数及已有xlrd内存读取归档XLS，不导入完整旧模块，不安装依赖。历史日值来自同日周图的另一运行，比较范围明确限制为月累计计算。
- 修改前27项、修改后27项通过，12行月累计结果、顺序和错误精确一致；模拟用例覆盖全年闰年，未重放全年历史数据。证据见BATCH04_RECORD.md和records/batch04-final-verification.json。
- 未修改用户学习项目、数据、模板、来源选择、人工修正或出图链路；不运行整套业务，不Git提交或推送。新代码差异与文档哈希单独记录，历史清单、ZIP和恢复件不改。

## 2026-10-28：按用户纠正，将原项目明确为学习入口

- 已从应用项目列表确认：jingdezhen_briefing_login(学习)指向原代码目录，jingdezhen_briefing_login(重构)指向本试验根目录；原目录根层含24个Python文件，源码仍在。
- 当前重构对话继续修改workspace/code。额外建立的jingdezhen_learning仅闲置保留，不删除，不再要求用户将其添加为学习项目。
- 仅纠正PROJECT_ROLES.md、README和交接说明，没有移动源码、修改业务代码、操作平台或变更Git。此前副本创建记录保留为历史。

## 2026-10-28：另外建立用户的旧代码学习目录

- 根据用户将AI重构与个人学习分开的要求，从第一批拆分前恢复源码建立../jingdezhen_learning；复制88项源码及文档，87项原样，forecast_system.py仅移除已识别密钥值。
- 没有复制正式业务材料或登录资料，没有运行项目业务。新增学习说明、AGENTS.md、来源清单及本目录PROJECT_ROLES.md。
- 学习项目独立初始化Git，不复制原.git、不提交、不设置远端或推送。Codex侧栏添加仍由用户完成，不将文件夹建立等同应用项目注册。
- 正式项目与第三批重构业务代码不改；当前对话继续在本目录workspace/code重构，两边不自动同步。以records/learning-project-verification.json的实际核验结果为准。

## 2026-10-28：第三批，首次拆分城市对比计算

- 修改范围：仅试验副本generate_weekly_charts.py；新增business及air_quality包、city_comparison.py和说明。正式业务文件不改。
- 行为：rank_eq迁到城市计算模块；city_week_payload的主体迁为build_city_week_statistics，保留旧函数名/参数及原报错类型。统计、排序及cutoff原本未被使用的行为保持不变。
- 基线与验证：以-I -S -B运行safety/run_city_statistics_checks.py baseline，然后candidate --baseline-run workspace/outputs/city_statistics_checks/baseline_20261028T094517_821292Z。旧计算对同次历史归档的输入/结果匹配，修改后18项精确对照通过；输入不变、其他周图语句结构不变。结果见BATCH03_RECORD.md和records/batch03-final-verification.json。
- 未验证范围：整份旧模块导入、完整周图/五图生成、Office/Node链路及全项目测试均未运行；不放行旧菜单，不切换正式入口。
- 过程修正：Python加载器探查编译缓存被拦截，仅改测试工具为直接读取新纯模块源码，不放宽输入规则。最终18项重新通过且无意外拦截，早先测试记录保留。
- 恢复：正式项目无需恢复；试验修改前源码在第一批ZIP及recovery-check中。历史清单不改，新差异记录在batch03-code-changes.json。

## 2026-10-28：第二批，新增固定离线检查入口

- 原因：复制材料并不能让旧程序自动使用试验路径，不能直接启动旧菜单。
- 新增：safety/run_offline_checks.py、offline_guard.py、test_offline_guard.py、Verify-Batch02State.ps1，以及使用说明和BATCH02_RECORD.md；更新本目录README和交接说明的最新状态。
- 行为：对获准材料做哈希、JSON路径、源码语法和已有成果清单检查；限制固定检查工具的读写，拒绝联网和外部子程序。
- 验证：以-I -S -B运行新入口，32项限制检查通过，205个复制件检查前后哈希一致，21份JSON可解析，49份Python源码仅作语法解析；两次运行结果分别保留。独立状态核验结果见records/batch02-final-verification.json，以实际生成内容为准。状态核验脚本的首轮JSON结果有效，但终端摘要显示空值；修正了字典的显示转换，旧结果保留。
- 限制：没有运行项目测试或真实业务，没有改统计和数据，没有给旧程序建立操作系统级隔离，没有验证历史成果可重现。
- 兼容与迁移：旧源码、原数据、三个ZIP及恢复件均保持原样；不替换原入口、不执行Git提交或推送。
