# 第十一批：每日五图离线材料准备拆分

2026-11-01。仅修改重构副本。旧学习项目、正式台账、缓存、模板和历史材料均未修改。

## 本批改动

新增 `data_sources/air_quality/daily_ledger_materials.py`，负责“只使用本地材料重新准备每日五图输入”的完整读取工作：

- 计算年度城市台账 Excel 路径；
- 生成上年同期/同月剔沙报表的缓存查询条件；
- 读取城市日值 JSON 台账和年度 Excel 人工有效值；
- 从本地官方报表缓存取得上年同期、上年同月参考报表；
- 读取四站小时台账和小时人工质控 Excel；
- 将所有缺失或无法读取的问题收集后一次性报告，不回退到在线下载。

原 `daily_ledger_only.py` 现在只保留兼容导出。`generate_daily_charts.py` 和测试代码仍可从旧模块导入原名称，本批没有改每日五图的主流程和在线下载流程。

## 验证

- 修改前：第十批台账检查15项通过。
- 修改后：第十批台账检查15项仍通过。
- 新旧 `city_ledger_workbook_path`、`dust_reference_query`、`load_ledger_only_materials` 三个函数的语法树完全一致。
- 旧入口仍导出 `DailyLedgerOnlyError`、`city_ledger_workbook_path`、`dust_reference_query`、`load_ledger_only_materials`。
- 修改模块通过 `py_compile`，`git diff --check`通过。
- 在不执行真实 Excel/平台操作的前提下，用假的 `xlrd` 导入占位检查了旧入口与新模块的对象一致性。

完整每日图集成测试仍不能运行，因为当前环境缺少 `xlrd`；本批没有安装依赖，也没有运行 Node.js、PowerShell、Excel/WPS、浏览器、登录、下载或正式出图。

## 未验证事项

没有验证真实缓存索引、真实台账、真实 Excel 人工确认、四站小时台账或正式每日五图输出。当前重构代码仍不能直接替换正式运行版本。

本轮未提交、未推送、未切换正式入口。
