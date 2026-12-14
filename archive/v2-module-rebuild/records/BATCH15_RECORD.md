# 第十五批：城市日值质控规则拆分

2026-11-01。仅修改重构副本 `workspace/code`。旧学习项目及正式业务材料未修改。

新增 `business/air_quality/daily_quality.py`，承接人工日值修正规则及 PM2.5/O3/AQI 异常上升筛查。旧 `generate_daily_charts.py` 入口和错误类型继续保留，阈值和输出状态不变。

使用原实现和新实现处理相同模拟输入，质控报告、修正审计与最终值一致。新增专项测试 4 项，连同此前 payload、空气质量输入、缓存、台账测试共 26 项通过；Python 语法检查及 `git diff --check` 通过。

完整每日五图导入仍受 `xlrd`、`PIL` 缺失限制。没有运行真实平台、下载、Excel/WPS、Node.js、PowerShell 或出图。已提交并推送至 `codex/refactor`。
