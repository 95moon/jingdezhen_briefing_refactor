# 第十四批：每日五图 payload 组装拆分

2026-11-01。仅修改重构副本。旧学习项目、正式台账、缓存、模板和历史材料均未修改。

## 本批改动

新增 `business/air_quality/daily_payload.py`，负责把已经准备好的每日五图数据组装成 `出图数据.json` 使用的内存 payload。它不负责下载、登录、浏览器、Excel 或图片导出，只接收数据和显式传入的规则函数。

迁出内容包括：

- 应用城市日值人工质控修正和年度 Excel 人工有效值；
- 生成城市日值与四站小时质控记录；
- 解析上年同期/同月剔沙报表；
- 生成年度、月度、单日和景德镇/赣州 PM2.5 差值数据；
- 组装来源文件、时间段、人工修正记录、小时数据和统计结果。

`generate_daily_charts.py` 保留原 `build_payload_from_prepared_daily_data` 函数签名，新增一个依赖组装函数，把原有规则和路径显式交给新模块。`build_live_payload`、`build_ledger_only_payload`、`run` 的调用位置没有改。

## 验证

- 旧入口函数签名保持一致；新模块增加显式 `dependencies` 参数，避免反向导入每日五图主脚本。
- 使用注入的模拟规则验证 payload 仍包含 `year`、`month`、`daily`、`hourly`、当前年度时间段、人工修正和 PM2.5 差值等原有结构。
- 第十三批空气质量输入、缓存和台账回归共21项通过；本批 payload 专项测试1项通过，合计22项。
- 修改模块通过 `py_compile`，`git diff --check`通过。
- 尝试导入完整 `generate_daily_charts.py` 时，环境先后缺少 `xlrd` 和 `PIL`，因此没有运行完整每日五图集成测试。

本批没有运行真实平台、Node.js、PowerShell、Excel/WPS、浏览器、下载或正式出图。

## 未验证事项

没有用正式台账、真实报表和正式模板完成旧 payload 与新 payload 的整条数据对照；图片导出链路仍在主脚本和运行时脚本中，尚未重构。

本轮已提交并推送到 `codex/refactor`；旧学习项目未修改。
