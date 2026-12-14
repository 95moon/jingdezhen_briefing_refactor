# 第六批：大气污染物报表解析

2026-10-28。只修改重构目录，用户的原代码学习项目不改。

## 改了什么

新增data_sources/air_pollutants/report_parsing.py，负责统一表头文字、寻找表头和列，以及把多张表里的城市日值转换为“城市→日期→PM2.5/O3/AQI”数据。按大气污染物输入归类，没有把噪声放进同一目录，也没有按每日五图/每周七图复制解析代码。

generate_daily_charts.py保留normalize_text、_find_header_row、_column_index、parse_city_daily四个旧入口，转交新模块。文件仍由原read_xls_matrix读取，逐表交给解析模块，不提前读取后面的文件。城市映射、日期和带标记数字的解释方法仍由原入口传入，未改规则。

周图、小时数据和同期报表仍能通过旧入口访问共享表头工具。**这不是已消除全部旧模块依赖**：周图目前仍从五图文件导入兼容入口；文件读取、日期/数值解释、台账与人工修正也尚未迁完。

## 修改前后检查

先建立修改前基线，再迁出代码，最后逐组比较。两次均通过：

| 检查 | 数量 |
| --- | ---: |
| 解析规则、覆盖顺序和错误 | 24 |
| 既有单日城市数据检查 | 18 |
| 既有累计计算检查 | 27 |
| 既有城市周统计检查 | 18 |
| 合计 | 87 |

另核对周图上年同期城市日值报表、五图四站31小时报表的完整解析结果，与旧解析一致。四站小时解析本身未迁移，只用来验证共享表头工具变化没有改变这份归档的解析结果；不能当作小时图或平台数据正确性验收。

历史单日数据仍与五图同次归档的保存结果一致。累计检查继续沿用第四批跨运行快照与月累计预期结果，其验证范围没有因本批增加而扩大。没有意外拦截事件，原表格输入未修改。

## 原样保留的行为

- 后面的文件整条覆盖同一城市同一天；即使后面的值为空，也会覆盖前面的有效值。
- 同一张表的重复记录也以后出现的整条为准。
- 只在前20行寻找表头；列按第一个包含字段文字的位置匹配，不新增重复列报错。
- 保留代码、名称、浮点形式代码、省级别名，以及前四个单元格回查城市名称的规则。
- 短行、未知城市、无效日期仍按原逻辑跳过；空值和无法解释的数值保留None。
- 返回对象仍是defaultdict(dict)，表头或列缺失的错误类型、文字保持。

没有借拆分改变来源优先级、统计口径或人工决定。以上说明当前行为，不代表已经证明这些规则在所有业务场景都合理。

## 证据位置

以下相对于本重构根目录：

| 内容 | 路径 |
| --- | --- |
| 独立解析模块 | workspace/code/data_sources/air_pollutants/report_parsing.py |
| 原兼容入口 | workspace/code/generate_daily_charts.py |
| 固定离线测试 | safety/run_report_parser_checks.py |
| 修改前基线 | workspace/outputs/report_parser_checks/baseline_20261028T113733_095943Z |
| 修改后对照 | workspace/outputs/report_parser_checks/candidate_20261028T113850_189453Z |
| 本批代码哈希 | records/batch06-code-changes.json |
| 本批源码目录文档哈希 | records/batch06-documentation-files.json |
| 学习项目、备份和恢复件核验 | records/batch06-final-verification.json，以实际生成内容为准 |

测试命令为已有Python加-X utf8 -I -S -B运行safety/run_report_parser_checks.py baseline，再运行candidate --baseline-run workspace/outputs/report_parser_checks/baseline_20261028T113733_095943Z。仅使用已有xlrd在内存读选定副本，没有打开Excel程序。没有导入整份旧业务模块或运行项目总测试。

## 停止位置

已分离三块城市计算/数据整理，并开始独立报表解析。尚未重构真实平台、统一存储、人工修订衔接或完整导出。完整业务仍不运行，不commit、不push。旧兼容函数继续保留，不因主体迁出就删除。
