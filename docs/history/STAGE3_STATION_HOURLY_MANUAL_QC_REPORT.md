# Stage 3：景德镇四国控站小时人工质控

## 新增/修改文件

- 修改 `station_hourly_ledger.py`：增加人工动作、唯一 effective 计算、Excel导入/导出和人工变更历史；平台raw更新时保留人工动作。
- 修改 `daily_ledger_only.py`：离线读取四站小时数据前导入年度人工Excel。
- 修改 `generate_daily_charts.py`：正常模式四站raw入账后导入人工Excel，再从JSON台账重建最终hourly payload。
- 新增 `chart_runtime/ledger_export_runtime/export_station_hourly_manual_ledger.mjs`。
- 新增 `chart_runtime/ledger_export_runtime/import_station_hourly_manual_ledger.mjs`。
- 新增 `chart_runtime/ledger_export_runtime/stage3_test_edit_station_hourly_ledger.mjs`（测试辅助）。
- 修改 `test_daily_local_reuse.py`：增加Stage3功能、Excel往返、在线/离线一致性和渲染边界测试。
- 新增年度人工工作簿 `空气质量数据台账/2026/景德镇四国控站小时值台账_2026.xlsx`。

## 人工Excel位置与权限

- 固定位置：`空气质量数据台账/<year>/景德镇四国控站小时值台账_<year>.xlsx`。
- 人工维护页采用宽表：一行=一个站点+一个观测小时，六污染物同一行维护。
- 黄色列可编辑：各污染物“操作/替换值”和末列“人工备注”；灰色raw列只读显示。
- 导入器只读取站点、观测时间和人工列；raw列即使被编辑也不会回写JSON。
- Excel没有effective公式；Python是唯一effective计算权。
- 工作簿不存在时按raw正常运行，不报错；正常模式在有长期raw后自动创建/更新工作簿。

## normal / exclude / replace

- 空白操作：无人工干预，底层按`normal`使用raw；Excel默认不批量显示`normal`。
- `normal`：仅用于明确确认并留审计说明；`effective_value = raw_numeric`，平台带标或非数值raw仍为空。
- `exclude`：`effective_value = None`，热力图对应小时留空。
- `replace`：必须填写有限数值的`manual_value`，该值成为`effective_value`。
- 将人工动作恢复为`normal`并清空人工值/说明后，effective恢复raw。

## effective生成与审计

- 主键仍为`station + observation_datetime`记录下的pollutant；人工粒度为站点+实际小时+污染物。
- raw保留`raw_text`、`raw_numeric`、`quality_marker`及原有`value/heatmap_value/quality_flag`字段。
- 人工动作、原值、替换值、说明和工作簿来源写入JSON `change_history`。
- 平台同一小时后来更新时只更新raw并记录官方变更；已有人工动作继续保留，effective按新raw/人工动作重算。
- 审计字段不进入渲染计算；Excel/PNG渲染器只读取最终`payload.hourly.pollutants.*.values`。

## 热力图与离线模式

- 31小时窗口和时间口径未改：统计日01时至次日07时。
- `build_hourly_payload_from_ledger`统一读取Python计算的effective值。
- 正常模式：平台/缓存raw入账 → 导入年度人工Excel → Python重算effective → 共用payload/渲染。
- `--ledger-only`：导入同一人工Excel → 读取长期小时JSON → Python重算effective → 共用payload/渲染；不联网。
- 全省国控站01时至次日00时的24小时城市日值核验链完全未改，未增加人工小时修改权。
- 四站人工动作不会写城市日值台账，也不会修改城市日均、累计或排名。

## 测试结果

- Stage3四站小时测试13项通过：normal、exclude、replace、raw不变、恢复raw、平台raw更新保留人工动作、Excel往返、缺Excel、在线/离线一致、渲染不二次执行审计等。
- Stage1/Stage2/Stage3本地数据复用测试共31项全部通过。
- 每日五图相关测试41项全部通过；全省24小时核验的只读与不自动删除测试继续通过。
- Python、Node、PowerShell相关语法检查全部通过。
- 真实统计日2026-08-28执行`--ledger-only`成功：31小时、4站、6污染物，生成出图数据、Excel、诊断文件和5张PNG。
- 真实宽表检查3060个“站点+小时”行（对应18360个污染物单元），默认人工操作全空、人工变化0。

## 尚未实现

- 未给全省24小时核验数据增加人工修正；它仍是只读核验助手。
- 未修改城市日值台账、每周七图、四站日均、全省小时核验算法或污染物业务规则。
- 未增加数据库、管理界面或第四阶段功能。
