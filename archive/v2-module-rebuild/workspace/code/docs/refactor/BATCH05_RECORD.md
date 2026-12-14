# 第五批：单日城市对比数据整理

2026-10-28。只修改重构副本，不修改用户的旧代码学习项目。

## 具体改动

将generate_daily_charts.py的build_daily_rows主体迁入已有business/air_quality/city_comparison.py，名称为build_daily_city_rows，没有新增业务文件。

输入是已准备好的城市日数据和目标日期，输出是按原城市顺序排列的PM2.5、O3、AQI数据。该函数不计算名次、不排序、不读取文件或应用人工修改，后续排名和图片输出保持原状。原build_daily_rows名称、参数和报错类型保留为转调入口。

对共享城市模块的源码结构检查确认，原rank_eq和build_city_week_statistics等语句保持不变；五图脚本除该函数和新导入外，其他语句与本批开始时一致。第四批的累计计算不改。

## 实际验证

先用2026-08-31五图同一次归档的city_daily_raw_daily_update_2026-08-30_2026-08-30.xls及出图数据.json建立修改前对照。沿用旧解析逻辑、已有xlrd在内存读副本，没有启动Excel。所选统计日没有归档中的当日人工修正，也没有Excel覆盖项，无需在测试中重做人工业务决定。

- 修改前：18项单日检查、18项已有周统计检查通过。
- 修改后：相同36项通过，值、顺序、报错一致，输入未变，没有意外拦截操作。
- 单日检查覆盖同次历史11市结果、城市顺序、数值转换、额外日期/城市、空记录、空值、缺字段、无效数字，以及原来接受零/负数的行为。缺字段继续保留原KeyError，没有借搬迁改变报错规则。
- 周统计检查使用第三批同次归档的输入与预期结果，核对共享模块扩展没有影响已有计算。

没有导入完整旧业务模块、重新生成图片、访问平台、训练模型或执行全项目测试。这是局部计算和数据整理的对照，不是五图/周图整条流程的验收。

## 证据位置

以下相对于本重构根目录：

| 内容 | 路径 |
| --- | --- |
| 新函数及已有周统计 | workspace/code/business/air_quality/city_comparison.py |
| 保留的五图调用入口 | workspace/code/generate_daily_charts.py |
| 固定离线测试 | safety/run_daily_city_checks.py |
| 修改前结果 | workspace/outputs/daily_city_checks/baseline_20261028T112848_436969Z |
| 修改后结果 | workspace/outputs/daily_city_checks/candidate_20261028T112929_266382Z |
| 代码及文档哈希 | records/batch05-code-changes.json、records/batch05-documentation-files.json |
| 保护原项目及备份的最终核验 | records/batch05-final-verification.json，以实际生成内容为准 |

测试命令：已有Python加-X utf8 -I -S -B运行safety/run_daily_city_checks.py baseline；再以candidate --baseline-run workspace/outputs/daily_city_checks/baseline_20261028T112848_436969Z运行。复用旧函数提取器时仅补充了本次审查所需的允许调用名称，没有放宽文件读写、网络或进程限制。

## 总体进度与停止位置

整个项目粗估约10%，详见PROGRESS.md。选定范围的安全准备已做，三块空气质量计算/数据整理已分离；台账存储、人工记录衔接、下载会话、模板导出以及噪声/简报/预测其余部分尚未重构。

后续应逐步处理数据解析和数据准备，并保留人工规则的现有行为。完整业务入口继续不运行，本批不commit或push。
