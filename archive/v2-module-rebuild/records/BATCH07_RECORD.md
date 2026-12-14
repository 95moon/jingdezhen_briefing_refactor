# 第七批：年、月同期剔沙报表解析

2026-10-29。当前继续重构，只修改本目录；相邻jingdezhen_briefing_login学习项目不改。

## 实际变更

将generate_daily_charts.py中的剔沙同期报表解析主体迁入已有data_sources/air_pollutants/report_parsing.py，新增filled_parent_headers、parse_dust_accumulation_table两个函数，没有新增业务模块文件。

旧_filled_parent_headers、parse_dust_accumulation名称及调用参数保留。旧入口仍用原read_xls_matrix读取文件，把表格内容、原数字解析方法、地区集合、文件名及异常类型交给新模块。年累计、月累计、缓存结构校验和本地材料检查继续从原函数调用；本次不修改调用位置，也不执行缓存更新。

这里识别的是两层表头和报表内的基础值/对比值，不决定原始/审核来源，不重新剔除沙尘、不修改统计标准，也不将报表基础值和对比值交换。上层累计计算仍以同期报表的基础值作为上年同期参考。

本目录还新增AGENTS.md，明确当前项目执行分批重构，旧目录的学习约定不代表本对话切换为教学。此前误判已纠正；PROJECT_ROLES.md和PROGRESS.md继续是目录分工及进度入口。

## 验证结果

先保存修改前基线，再迁移，再使用相同材料和场景逐项比较。

| 检查组 | 修改前 | 修改后 |
| --- | ---: | ---: |
| 城市日表及共享表头规则 | 24通过 | 24通过 |
| 单日城市数据整理 | 18通过 | 18通过 |
| 城市累计统计 | 27通过 | 27通过 |
| 城市周统计 | 18通过 | 18通过 |
| 同期剔沙报表 | 25通过 | 25通过 |
| 合计 | 112通过 | 112通过 |

同期组覆盖基础值/对比值不混列、合并表头补齐、行顺序、重复地区、缺地区/省行、四项必需数值无效、带标记数值、缺少/重复列、表头位置及原短行异常行为。基线还比较了重构前当前副本和第一批恢复件选中函数，确认不是只把旧输出当成新预期。

年、月两份历史同期XLS均取自五图同一次2026-08-31归档：分别读取2025-01-01至2025-08-30、2025-08-01至2025-08-30报表。其11市基础值与该次出图数据.json保存的上年PM2.5和优良率参考值精确一致。省行由上层按城市值计算，不能拿报表省行直接冒充累计表省行。

年、月报表完整解析结果也逐项比较新旧一致；这不等于独立核验了外部报表的每一个值。继续比较第六批的城市同期报表和四站小时报表解析结果，两份均一致。

各输入在检查前后哈希未变，无意外拦截事件。源码结构检查确认五图文件除两个兼容函数及解析导入外的语句不变，解析模块原有函数和导入也不变。旧业务计算模块和学习项目另按本批开始状态核对。

## 证据位置

以下均相对于本重构根目录：

| 内容 | 路径 |
| --- | --- |
| 解析主体 | workspace/code/data_sources/air_pollutants/report_parsing.py |
| 原兼容入口 | workspace/code/generate_daily_charts.py |
| 固定离线检查 | safety/run_dust_report_checks.py |
| 修改前结果 | workspace/outputs/dust_report_checks/baseline_20261029T082312_500379Z |
| 修改后结果 | workspace/outputs/dust_report_checks/candidate_20261029T082448_870838Z |
| 两个业务文件的变更哈希 | records/batch07-code-changes.json |
| 源码目录文档哈希 | records/batch07-documentation-files.json |
| 学习项目、备份及恢复件核验 | records/batch07-final-verification.json，以实际生成内容为准 |

实际命令：已有Python加-X utf8 -I -S -B运行safety/run_dust_report_checks.py baseline；再运行candidate --baseline-run workspace/outputs/dust_report_checks/baseline_20261029T082312_500379Z。只使用已有xlrd在内存读取已备份XLS，未启动Excel。原提取器仅增加两个本批审查过的函数名，文件、网络和外部进程限制不变。

## 尚未验证及停止位置

未导入完整旧业务模块或运行全项目测试，未重现五图/周图完整出图、全年当前期历史累计或真实平台流程。既有月累计跨运行快照的验证限制仍然存在，不因同期报表验证而解除。没有Git提交或push，没有正式入口切换。

当前仍是局部计算与解析逐步独立；下一步应处理数值/日期解析及其共用依赖，或将经验证的数据读取衔接拆开，不应直接删除旧兼容入口。
