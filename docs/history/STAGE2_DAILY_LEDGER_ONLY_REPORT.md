# 第二阶段：每日五图从台账完全离线重生成

## 1. 新增/修改文件

- 新增 `daily_ledger_only.py`：严格只读本地材料，汇总缺失项，不含登录或下载入口。
- 修改 `generate_daily_charts.py`：新增 `--ledger-only`，拆出在线/离线共用 payload 计算，保留原渲染与归档流程。
- 修改 `official_report_cache.py`：增加两类官方累计报表的精确请求只读接口。
- 修改 `station_hourly_ledger.py`：增加指定窗口的严格离线查询，无需保留原31小时文件才能读台账。
- 修改 `city_daily_ledger.py`：人工值导入可显式指定工作簿，默认正式路径不变。
- 修改 `chart_runtime/update_original_template.mjs`：历史统计日可按汇报日正确命名Excel/PNG，图表内容日期不变。
- 修改 `chart_runtime/ledger_export_runtime/import_city_daily_manual_overrides.mjs`：兼容现有台账的“人工确认”和新版“人工修改说明”列名。
- 新增/修改测试：`test_daily_local_reuse.py`、`test_daily_charts.py`、`stage2_test_edit_city_ledger.mjs`。

## 2. 离线入口

```powershell
.\.venv\Scripts\python.exe generate_daily_charts.py --ledger-only --date YYYY-MM-DD
```

- `--date` 是数据统计日；如需指定归档/图片汇报日，加 `--report-date YYYY-MM-DD`。
- `--ledger-only` 禁止与 `--show-browser`、`--sample`、`--download-only` 组合。
- 仍输出 `出图数据.json`、Excel、5张PNG、质控/材料诊断和 manifest。

## 3. 五张图的离线来源

| 图 | 数据来源 |
|---|---|
| 图1 年累计 | 城市日值台账 effective PM2.5/AQI + 精确匹配的上年同期剔沙审核累计缓存 |
| 图2 月累计 | 城市日值台账 effective PM2.5/AQI + 精确匹配的上年同月剔沙审核累计缓存 |
| 图3 小时热力图 | 四国控站长期小时台账的原有31小时窗口，继承六污染物和质量标记处理 |
| 图4 PM2.5排名 | 统计日城市日值台账 effective PM2.5 |
| 图5 O3排名 | 统计日城市日值台账 effective O3 |

## 4. Excel人工有效值

- 每次离线开始都重新读取 `空气质量数据台账/<年份>/所有地市日数据更新台账_<年份>.xlsx`。
- 继续复用 `import_excel_manual_overrides` 和 `apply_excel_manual_overrides`；优先级与正式流程一致，Excel人工有效值覆盖台账 effective 值。
- 真实台账的临时副本实测：赣州PM2.5 `14→17→14`，payload及相关差值同步变化并恢复；正式台账哈希不变。

## 5. 严格不联网与缺失处理

- 离线分支在任何登录状态检查、Playwright或下载函数之前进入，严格只调用本地只读API。
- 测试中将网页下载和Playwright入口替换为立即报错，离线构建仍成功。
- manifest明确记录 `mode/data_mode=ledger_only_offline`、`network_access=forbidden`。
- 缺城市日值、年度Excel、精确同比缓存或小时台账时，一次列出全部缺失内容并失败；不下载、不选近似日期、不fallback。

## 6. 结果对比与测试

- 比较正常成功归档 `20260828_080905` 与严格离线归档 `20260829_014328`：`year.rows`、`month.rows`、`daily.rows`、`hourly`和景德镇-赣州PM2.5差值全部一致。
- 离线归档已成功生成1个Excel和5张非空PNG，图片已目视检查。
- 本轮尝试重新执行在线正常模式时，现有登录会话已失效；因此用已有的真实成功正常归档作对照，未改写其文件。
- Python编译、三份Node脚本语法检查通过。
- 121项相关测试全部通过，包括第一阶段缓存复用、日图、城市/区县台账、下载中心、简报和周图回归。

## 7. 尚未实现（按本阶段范围保留）

- 未修改每周七图数据源，未新建四站日均台账。
- 未实现小时值人工剔除/修正Excel，未改城市日值来源政策。
- 离线模式不重新执行全省小时交叉质控；只使用已准备的出图必需本地材料。
- 未进入第三阶段。
