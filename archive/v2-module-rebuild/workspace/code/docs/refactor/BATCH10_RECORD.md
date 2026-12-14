# 第十批：城市日值台账文件接口拆分

2026-11-01。仅修改 `workspace/code` 重构副本。旧学习项目、正式台账、模板、缓存和历史材料均未修改。

## 本批改动

新增 `data_sources/air_quality/city_daily_ledger_storage.py`，负责城市日值台账的文件接口：

- 从 JSON 文件读取台账；
- 原子保存 JSON 台账；
- 读取人工修正 JSON 并调用第九批规则；
- 通过 Node.js 调用 Excel 导入器，读取年度台账中的人工确认值；
- 将人工确认值应用到内存数据；
- 通过 Node.js 调用 Excel 导出器，生成年度台账工作簿。

`city_daily_ledger.py` 现在只作为兼容入口：它把原来可被其他程序导入的函数重新导出到“规则模块”和“存储模块”。每日图、每周图、简报和离线台账仍然可以使用原来的 `from city_daily_ledger import ...`，本批没有改这些调用者。

本批没有启动 Node.js、Excel、WPS、PowerShell、平台登录、下载或正式出图。没有改变 JSON 字段、人工修正规则、Excel 确认值优先级或错误行为。

## 验证

- 修改前：第九批已有城市台账检查14项通过。
- 修改后：城市台账规则、JSON文件接口、兼容入口检查15项通过。
- 修改后的三个Python模块和测试文件通过 `py_compile`。
- `load_ledger`、`save_ledger`、`import_excel_manual_overrides`、`export_excel_view` 与重构前代码的语法树一致；第九批的两个人工修正适配器仍调用规则模块。
- 检查每日图、每周图、简报和离线台账所导入的旧函数名称，全部能从兼容入口解析。
- `git diff --check`通过。

完整每日图集成测试没有运行成功，因为当前两个 Python 环境都缺少项目依赖 `xlrd`。这不是本批代码失败，而是验证环境缺依赖；因此不能宣称整套每日图可以运行。

## 文件和记录

- 规则模块：`workspace/code/business/air_quality/city_daily_ledger_rules.py`
- 存储模块：`workspace/code/data_sources/air_quality/city_daily_ledger_storage.py`
- 兼容入口：`workspace/code/city_daily_ledger.py`
- 测试：`workspace/code/tests/test_city_daily_ledger_rules.py`
- 离线证据：`workspace/outputs/batch10-ledger-storage-20261101/`

## 未验证事项

真实 Excel 人工编辑、Node.js 导入/导出、正式台账路径、完整每日五图和每周七图仍未验证。当前重构代码仍不能直接替换正式运行版本。

本轮未提交、未推送、未切换正式入口。
