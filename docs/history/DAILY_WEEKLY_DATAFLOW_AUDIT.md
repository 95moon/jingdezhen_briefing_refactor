# 1. 每日五图完整数据流

正式运行的统计日默认为汇报日的前一天；归档目录为 `每日图表归档/<汇报日>/<时间戳>/`，平台下载件进入其 `下载数据/` 子目录。来源：`generate_daily_charts.py::run`、`generate_daily_charts.py::daily_download_directory`。

| 数据名称 | 平台/本地来源 | 下载函数 | 下载范围 | 原始文件保存位置 | 解析函数 | 是否进入长期台账 | 台账文件 | 后续计算/图表用途 |
|---|---|---|---|---|---|---|---|---|
| 全省城市日值 raw（PM2.5、O3、AQI） | 空气质量平台“城市日均值现状表”；十五五、49个国控站、新标准，`VerityState=0` | `generate_briefing.py::download_city_daily_data` | 每次仅统计日1天 | `下载数据/city_daily_raw_daily_update_<日>_<日>.xls`；同时写 `national_stations.json` | `generate_daily_charts.py::parse_city_daily` | 是；按城市、日期、版本保存 | `private/所有地市日数据更新台账.json` | 当日PM2.5/O3排名；本月/本年累计；景德镇—赣州PM2.5累计差值；近14日城市日值提示性质控。来源：`generate_daily_charts.py::build_live_payload` |
| 全省城市日值 reviewed | 同一平台和站点范围；新标准，`VerityState=1` | `generate_briefing.py::download_city_daily_data` | 仅当上月台账标记到期且未完成时，下载上月整月 | `下载数据/city_daily_reviewed_monthly_update_<月初>_<月末>.xls` | `generate_daily_charts.py::parse_city_daily` | 是；与 raw 并存 | 同上；并写 `monthly_review_records` | 每月10日起作为上月及更早月份的 effective data。来源：`city_daily_ledger.py::monthly_review_refresh_required`、`generate_daily_charts.py::build_live_payload` |
| 本年更早的 raw/reviewed 城市日值 | 本地长期台账 | 无 | 年初至统计日前；按来源政策分段读取 | 不新下载 | `city_daily_ledger.py::materialize` | 已在台账 | 同上 | 本年/本月累计、累计差值及质控历史基线 |
| 上年同期剔沙审核累计报表 | 空气质量平台“全省各设区市浓度及同比变化情况（剔除沙尘）”；新标准，审核 | `generate_daily_charts.py::download_text_report` | 上年1月1日至上年同日 | `下载数据/剔沙审核_新标准_年同期_<起>_<止>.xls` | `generate_daily_charts.py::parse_dust_accumulation` | 否 | 无 | 年累计表的上年同期PM2.5、优良率及同比基准；这是平台累计报表，不是逐日数据 |
| 上年同月剔沙审核累计报表 | 同上 | `generate_daily_charts.py::download_text_report` | 上年同月1日至上年同日 | `下载数据/剔沙审核_新标准_月同期_<起>_<止>.xls` | `generate_daily_charts.py::parse_dust_accumulation` | 否 | 无 | 月累计表的上年同月PM2.5、优良率及同比基准 |
| 全省国控站小时PM2.5质控数据 | 空气质量平台“站点监测数据查询→小时值”；全省十五五国控站，原始 | `generate_daily_charts.py::download_text_report` | 统计日00:00—23:00 | `下载数据/全省国控站小时质控_<日>_00至23.xls` | `generate_daily_charts.py::assess_city_daily_with_station_hours`（内部读表） | 否 | 无；只留在单次运行归档 | 复算各站日均和城市日均、识别带标值/缺测/尖峰、与城市日值交叉核对；不进入五张图的数据替换链 |
| 景德镇四国控站31小时六污染物数据 | 同一站点报表；部陶研所、老干部活动中心、青少年活动中心、兽医站；原始小时值 | `generate_daily_charts.py::download_text_report` | 统计日01:00至次日07:00，共31小时 | `下载数据/四国控站小时值_<日>_01至<次日>_07.xls` | `generate_daily_charts.py::parse_hourly` | 否 | 无；只留在单次运行归档 | 小时热力图；PM2.5、PM10、SO2、NO2、CO、O3全部使用。带字符标记值在热力图中置空 |
| 城市日值固定人工修正 | 本地JSON | 无 | 配置中本年且不晚于统计日的全部修正 | `每日图表人工质控修正.json` | `generate_daily_charts.py::apply_city_daily_quality_corrections` | 是固定配置，但不是观测台账版本 | 该JSON自身 | 在台账物化后覆盖 effective data；影响后续累计、排名和差值 |
| 城市日值Excel人工有效值 | 本地年度Excel的“所有地市日数据更新”工作表D:F列 | 无；运行开始先导入 | 年度工作簿中所有与程序默认值不同的有效值 | `空气质量数据台账/<年>/所有地市日数据更新台账_<年>.xlsx` | `city_daily_ledger.py::import_excel_manual_overrides` → `chart_runtime/ledger_export_runtime/import_city_daily_manual_overrides.mjs` | 是人工覆盖记录；当前审计时目标JSON尚未生成 | `private/所有地市日数据人工确认.json`（首次成功导入时创建） | 在固定人工修正之后再次覆盖 effective data，随后进入累计、排名和差值。来源：`generate_daily_charts.py::build_live_payload` |
| 年度Excel台账展示 | 本地JSON台账、固定修正、人工覆盖；附带县区台账页 | 无联网 | 当前年份 | 上述年度Excel | `city_daily_ledger.py::export_excel_view` → `chart_runtime/ledger_export_runtime/export_city_daily_ledger.mjs` | 是JSON台账的人工作业视图，不是单独的基础观测存储 | 城市、县区两个JSON及人工覆盖JSON | 供人工查看/修改城市有效PM2.5、O3、AQI；每日五图运行会在下载前读取其修改 |

来源政策：`pollutant_source_policy.py::split_reviewed_and_raw_periods` 与 `generate_daily_charts.py::current_year_daily_periods` 均规定本月为 raw；每月1—9日上月也为 raw；从10日起上月及更早为 reviewed。月度刷新是否执行还要读取台账中的明确 `pending/completed` 记录，而不是根据数据行猜测。来源：`city_daily_ledger.py::monthly_review_refresh_required`。

```text
空气质量平台【联网】/年度Excel与JSON【本地】
→ 下载到单次归档【联网】
→ raw/reviewed城市日值写长期JSON台账【本地】；其余报表和小时表仅留单次归档
→ 按日期选择raw/reviewed，再叠加固定修正和Excel人工有效值【本地】
→ effective daily → 出图数据.json【本地】
→ 原模板Excel更新【本地】
→ 5张PNG【本地】
```

渲染入口实际为：默认 `generate_daily_charts.py::run_builder` → `chart_runtime/update_original_template.mjs`；`--manual-screenshot` 为 `generate_daily_charts.py::run_native_excel_update` → `chart_runtime/update_excel_native.ps1`。`chart_runtime/build_daily_charts.mjs` 当前没有被 `generate_daily_charts.py` 调用。

# 2. 每日五张图逐图依赖关系

| 图 | 图名/内容 | 直接使用的数据 | 使用的函数/字段 | 是否可仅靠现有长期台账重生成 | 目前还缺什么本地长期数据 |
|---|---|---|---|---|---|
| 1 | 年累计 | 本年1月1日至统计日的11市 effective PM2.5、AQI；上年同期剔沙累计报表 | `generate_daily_charts.py::build_accumulation_rows_from_daily`；`payload.year.rows` | 否 | 上年同期剔沙累计报表没有长期台账；正式CLI也没有只读台账的离线入口 |
| 2 | 月累计 | 本月1日至统计日的11市 effective PM2.5、AQI；上年同月剔沙累计报表 | 同上；`payload.month.rows` | 否 | 上年同月剔沙累计报表没有长期台账 |
| 3 | 小时热力图 | 四国控站31小时的PM2.5、PM10、SO2、NO2、CO、O3 | `generate_daily_charts.py::parse_hourly`；`payload.hourly.pollutants` | 否 | 四站小时长期台账 |
| 4 | PM2.5全省排名 | 统计日11市 effective PM2.5 | `generate_daily_charts.py::build_daily_rows`；`payload.daily.rows[].pm25`；渲染端升序排序和 `RANK.EQ` | 数据上可以，当前正式CLI不支持纯离线 | 无额外基础数据；缺的是正式离线重生成入口 |
| 5 | O3全省排名 | 统计日11市 effective O3 | `generate_daily_charts.py::build_daily_rows`；`payload.daily.rows[].o3` | 数据上可以，当前正式CLI不支持纯离线 | 无额外基础数据；缺的是正式离线重生成入口 |

城市日值Excel人工值的实际影响：

- 修改任意历史日的“有效PM2.5”会进入年累计；若日期属于统计月也进入月累计。仅当修改日就是统计日时才改变PM2.5排名。修改景德镇市或赣州市PM2.5还会改变附加的累计差值TXT。来源：`city_daily_ledger.py::import_excel_manual_overrides`、`generate_daily_charts.py::build_accumulation_rows_from_daily`、`generate_daily_charts.py::build_jingdezhen_ganzhou_pm25_difference`。
- 修改“有效AQI”会改变年/月累计中的优良率和污染天数；不会改变两张污染物排名图。来源：`generate_daily_charts.py::build_accumulation_rows_from_daily`。
- 修改“有效O3”只在该日期为统计日时改变O3排名；年/月累计函数不使用O3。来源：`generate_daily_charts.py::build_daily_rows`。
- 小时热力图完全不读取城市日值Excel台账。来源：`generate_daily_charts.py::parse_hourly`。
- Excel人工值只被每日五图流程导入。`generate_weekly_charts.py`不读取城市台账；`generate_briefing.py`当前也只应用固定JSON修正，没有调用Excel人工值导入/应用函数。

站点小时值的实际情况：每日四站31小时表和全省00—23时质控表都没有长期台账。修改某次归档里的站点小时文件，当前没有“从该归档离线重跑每日五图”的CLI；全省质控函数产生的“诊断性剔除后均值”也不会自动改写城市日值。来源：`generate_daily_charts.py::assess_city_daily_with_station_hours`、`generate_daily_charts.py::run`。

# 3. 每周七图完整数据流

周图截止日为汇报日前已经结束的最近一个星期日；若汇报日本身是星期日，则取前一个星期日。上周区间为截止日前6日至截止日。来源：`generate_weekly_charts.py::last_completed_sunday`。

| 数据名称 | 来源 | 下载函数 | 下载范围 | 原始归档 | 解析函数 | 是否已有长期台账 | 图表用途 |
|---|---|---|---|---|---|---|---|
| 本年城市日均 reviewed 段（基础逐日观测） | 空气质量平台城市日均值；十五五国控站 | `generate_briefing.py::download_city_daily_data` | 日历网格起始日（当月1日所在周的星期一）至 raw 起点前1日；仅存在时下载 | `每周图表归档/<汇报日>/<运行>/原始数据/city_daily_weekly_current_calendar_reviewed_<起>_<止>.xls` | `generate_daily_charts.py::parse_city_daily` | 城市长期台账已有同类数据，但周图不读取 | 本年PM2.5/O3日历图的上月引导日 |
| 本年城市日均 raw 段（基础逐日观测） | 同上，原始 | 同上 | 按1—9日/10日政策确定的 raw 起点至周截止日 | `原始数据/city_daily_weekly_current_calendar_raw_<起>_<止>.xls` | 同上 | 城市长期台账已有同类数据，但周图不读取 | 本年日历图；最近完整自然周11市逐日值、景德镇日排名和11市周均 |
| 上年同月完整月份城市日均 reviewed（基础逐日观测） | 同一平台；审核，调用参数 `NsType=1` | 同上 | 上年对应月份1日至月末 | `原始数据/city_daily_weekly_prior_full_month_reviewed_<起>_<止>.xls` | 同上 | 未写入城市长期台账 | 上年PM2.5/O3日历图 |
| 景德镇四国控站PM2.5日均 raw（基础逐日观测，不是小时值） | 空气质量平台“站点监测数据查询→日均值” | `generate_daily_charts.py::download_text_report`，`select_daily=True` | 最近完整自然周7天 | `原始数据/四国控站日均原始_<周一>_<周日>.xls` | `generate_weekly_charts.py::parse_station_daily` | 否 | 四站浓度及距平表、PM2.5距平图 |
| 全省区县累计同比 raw（平台已计算累计报表） | 空气质量平台“区县浓度及同比变化情况表”；十五五国控＋省控 | `generate_weekly_charts.py::download_text_report` | 本年1月1日至周截止日 | `原始数据/区县累计同比_原始_<年初>_<截止>.xls` | `generate_weekly_charts.py::parse_county_comparison` | 否；现有县区日值台账只含景德镇四县单日PM2.5，内容不等价 | 区县累计PM2.5、优良率、同比及排名表；程序重算省内/市内排名，但浓度、优良率和同比直接取报表 |
| 噪声本年审核段日均记录（基础逐日观测） | 噪声模块下载器的周达标率材料 | `generate_weekly_charts.py::run_noise_download` 间接调用 `noise_briefing/noise_download.py` | 本年1月1日至截止日前2日 | `原始数据/噪声日均值_审核_本年截至末两日前_<起>至<止>.xlsx` | `generate_weekly_charts.py::parse_noise_query_rows` | 周图流程不读取长期噪声台账；仅使用本次文件 | 与末两日raw合并后计算中心城区噪声达标率 |
| 噪声本年末两日raw记录（基础逐日观测） | 同上 | 同上 | `max(本年1月1日, 截止日前1日)`至截止日 | `原始数据/噪声日均值_原始_本年末两日_<起>至<止>.xlsx` | 同上 | 同上 | 同上；raw在重叠时覆盖reviewed。来源：`generate_weekly_charts.py::merge_noise_records` |
| 全国国控站清单 | 空气质量平台站点选择器 | 随城市日均下载返回并保存 | 当次选择器全部49站 | `原始数据/national_stations.json` | JSON直接读取 | 否；仅同汇报日运行间缓存 | 在线时据此选四个景德镇国控站；离线且四站日均文件已齐时不是必需文件 |
| 区县国控＋省控站清单 | 空气质量平台县区站点选择器 | `generate_weekly_charts.py::load_county_comparison_stations` | 全省十五五国控＋省控 | `原始数据/county_comparison_stations.json` | JSON直接生成 | 否 | 仅用于在线提交区县累计同比报表查询，不直接出图 |

周图所有下载件只进入本次运行的 `原始数据/`。`generate_weekly_charts.py::download_payload`没有调用 `city_daily_ledger.py` 或 `county_daily_ledger.py`。

```text
空气质量平台/噪声下载模块【联网；existing-run-dir时不执行】
→ 原始数据/【本地归档】
→ 解析、合并和计算【本地；无空气质量长期台账读取】
→ 每周图表数据台账.json（单次payload快照）【本地】
→ 3个模板Excel【本地】
→ 7张PNG【本地】
```

# 4. 每周七张图逐图依赖关系

| 图 | 图名/内容 | 直接输入 | 是否重新从基础数据计算 | 是否直接采用平台累计报表 | 是否适合以后从长期台账生成 |
|---|---|---|---|---|---|
| 1 | PM2.5、O3日历图 | 上年同月景德镇逐日PM2.5/O3；本年当月及日历引导日的景德镇逐日PM2.5/O3 | 是；`calendar_values`选日值，`update_weekly_excel_native.ps1::Write-CalendarWorkbook`写日历并计算月PM2.5均值、O3 P90 | 否 | 数据形态适合；当前周图未接长期台账 |
| 2 | 区县累计浓度及优良率 | `county_rows`：四县PM2.5、优良率、同比及程序计算的排名 | 只重算省/市排名 | 是；指标值来自平台年初至截止日累计报表 | 不等同于基础观测台账；当前县区日值台账也不足以复原优良率和同比 |
| 3 | 上周PM2.5浓度及省排名情况 | 最近7天11市PM2.5日均，景德镇逐日值及当日省排名 | 是；`generate_weekly_charts.py::city_week_payload`逐日排名 | 否 | 适合，但当前不读城市长期台账 |
| 4 | PM2.5周均值对比 | 最近7天11市PM2.5日均 | 是；`city_week_payload`算各市7日均值及全省均值 | 否 | 适合，但当前不读城市长期台账 |
| 5 | 四国控站PM2.5浓度及距平表 | 四站最近7天PM2.5日均 | 是；Excel按日算四站均值、各站距平，并算周平均 | 否 | 适合；当前没有站点日均长期台账 |
| 6 | PM2.5浓度距平图 | 与图5相同的四站日均及其计算结果 | 是；直接使用图5工作表的距平结果 | 否 | 适合；当前没有站点日均长期台账 |
| 7 | 中心城区噪声达标率统计表 | 本年7站逐日站点类型和Ln；审核段＋末两日raw | 是；`generate_weekly_charts.py::calculate_noise_rates`按阈值和累计日历天数计算，Excel公式再次核对 | 否 | 数据形态适合；当前周图入口只读本次噪声文件 |

图2的基础数值、图3—6的基础日值、图7的基础Ln记录是三种不同层级：图2直接采用平台累计报表；图3—6从城市/站点逐日观测计算；图7从噪声逐日记录计算。

# 5. 当前已有的长期台账

| 台账 | 文件 | 保存的数据 | raw/reviewed | 人工修正 | Excel人工质控 | 被哪些功能读取 |
|---|---|---|---|---|---|---|
| 全省城市日值主台账 | `private/所有地市日数据更新台账.json` | 11市（以及实际JSON中可存在的江西省）按日PM2.5、O3、AQI；来源文件、下载时间、变更历史、月度审核记录 | raw/reviewed并存；物化时由调用方传入raw起点 | 固定修正不写回观测版本，物化后叠加 | 人工值另存JSON后叠加 | 每日五图；空气质量简报。每周七图不读 |
| 城市日值年度Excel作业视图 | `空气质量数据台账/<年>/所有地市日数据更新台账_<年>.xlsx` | 城市有效值、平台raw/reviewed PM2.5、月度审核记录、县区日值、来源变更 | 展示两版本并给出有效版本 | 展示固定修正 | D:F有效值和“人工修改说明”为人工入口；每日运行先读 | 每日五图导入；简报与周图不导入 |
| 城市Excel人工覆盖记录 | `private/所有地市日数据人工确认.json` | 与程序默认值不同的城市/日期/污染物人工有效值及变更史 | 位于raw/reviewed选择之后，优先级最高 | 可覆盖固定修正后的值 | 是 | 仅 `generate_daily_charts.py::build_live_payload`；审计时文件尚未实际生成 |
| 固定人工质控修正 | `每日图表人工质控修正.json` | 已确认的城市、日期、污染物、原值容许集合、修正值、原因 | 不属于raw/reviewed版本 | 是 | 否 | 每日五图和空气质量简报 |
| 景德镇县区日值台账 | `private/景德镇县区日值更新台账.json` | 昌江区、珠山区、浮梁县、乐平市按日PM2.5、来源文件、下载时间、变更史 | 仅raw | 无 | 无；仅被导出到年度Excel的“县区日值更新”页 | 由空气质量简报写入；每日五图不用于计算；每周七图不读 |
| 单次周图payload快照 | `<周图运行>/每周图表数据台账.json` | 当次七图已经整理的city_days、city_means、station_days、calendar、county_rows、noise_records/rates等 | 当次合并结果 | 无 | 无 | 周图渲染；不是跨日增量长期台账，`--existing-run-dir`仍会从原始文件重建它 |

`city_daily_ledger.py`当前完整能力：`new_ledger/load_ledger/save_ledger`；`merge_source`保存raw/reviewed快照并记录变值历史、raw月份pending标志；`missing_dates`检查完整性；`monthly_review_refresh_required`只读明确到期标志；`record_completed_monthly_review`登记审核完成；`materialize`按传入raw起点选版本；`apply_manual_corrections`应用固定修正（当前由简报调用，每日五图使用 `generate_daily_charts.py::apply_city_daily_quality_corrections`）；`import_excel_manual_overrides/apply_excel_manual_overrides`导入并应用Excel人工值；`export_excel_view`生成年台账工作簿。

`county_daily_ledger.py`当前完整能力：`load_county_ledger`与`update_county_ledger`；只增量保存指定日四县PM2.5 raw、来源和变更史，不提供reviewed版本、人工修正、区间物化或图表读取函数。

核实结果：

1. `generate_daily_charts.py::build_live_payload`会先调用 `import_excel_manual_overrides`，后调用 `apply_excel_manual_overrides`，所以每日五图读取Excel人工有效值。
2. `generate_weekly_charts.py`没有导入或读取 `city_daily_ledger.py`。
3. 每日/每周空气质量流程都不存在站点小时长期台账。
4. 每周四国控站使用的是平台站点**日均值**，不是由小时值现场计算；不存在站点日均长期台账。来源：`generate_weekly_charts.py::parse_station_daily`、`download_payload`。
5. 全省小时质控只写单次运行的JSON/TXT报告；`policy.automatic_exclusion=False`，诊断性剔除均值不替换城市raw。来源：`generate_daily_charts.py::assess_city_daily_with_station_hours`、`write_station_hourly_daily_quality_control`。

# 6. 重复下载/重复数据源

| 数据 | 每日是否下载 | 周图是否再次下载 | 简报/其他是否也下载 | 是否已经存在可复用长期台账 |
|---|---|---|---|---|
| 统计日全省城市日值raw | 是，仅1天 | 是；周图按日历所需范围重新下载，且不读台账 | 空气质量简报也单独下载同一统计日1天；`download_center.py::commands`会并行启动每日和简报 | 是，城市日值JSON台账；每日和简报使用，周图未使用 |
| 上月城市日值reviewed | 每日仅在明确月度标记到期时下载并入台账 | 周图按日历范围再次下载reviewed段 | 简报也可能执行同一个月度刷新并写同一城市台账 | 是；周图未使用 |
| 上年同月城市日值reviewed | 每日不下载逐日值，而下载剔沙累计报表 | 周图下载上年完整同月逐日城市日值 | 简报本年计算不使用该周图文件 | 没有覆盖该上年月份的周图专用长期台账 |
| 景德镇四站数据 | 每日下载31小时六污染物 | 周图另下载7天PM2.5日均 | 预测等其他流程存在小时查询，但不在本审计范围 | 无小时台账；无站点日均台账。小时与日均不是同一数据粒度 |
| 全省站点小时PM2.5 | 每日下载00—23时用于质控 | 否 | 本审计范围内无相同周图下载 | 无 |
| 景德镇县区数据 | 每日五图不下载 | 周图下载全省区县年累计同比报表 | 简报下载景德镇四县单日PM2.5并写县区台账 | 有单日PM2.5台账，但与周图所需累计优良率、同比报表不等价 |
| 噪声逐日数据 | 每日五图不下载 | 周图通过噪声模块准备本年审核段＋末两日raw | 噪声日报流程独立运行 | 周图源码不读取任何长期噪声台账，只复用同汇报日周图归档文件 |
| 国控/省控站点清单 | 每日城市下载时查询并写本次 `national_stations.json` | 周图在线准备时再次查询；只在同日周图运行间复用JSON | 简报城市/县区下载也查询 | 无共享长期站点清单 |

最明确的“已有台账仍重复下载”是周图城市日值：`generate_weekly_charts.py::download_payload`总是读取/下载周图归档中的城市日均Excel，从不调用 `city_daily_ledger.py::materialize`。另外，每日五图与空气质量简报会分别下载同一天的城市raw，随后都写入同一个城市台账。来源：`download_center.py::commands`、`generate_daily_charts.py::build_live_payload`、`generate_briefing.py::run`。

# 7. 当前离线能力

- 每日五图没有正式数据的完全离线重生成入口。`generate_daily_charts.py::parse_args`没有 `--existing-run-dir`；除 `--sample` 外，`run`总会进入 `build_live_payload`并调用平台下载。`--manual-screenshot`只切换Excel/PNG渲染器，不改变联网取数。
- 每日 `--download-only`仍先完成全部下载、台账更新、质控和payload计算，只跳过Excel/PNG；之后没有官方参数用该归档继续离线生成。
- 每周 `--existing-run-dir`先由 `generate_weekly_charts.py::resolve_existing_run_dir`锁定已有运行目录，再调用 `download_payload(..., existing_only=True)`。它不是直接读取旧的 `每周图表数据台账.json`，而是重新验证、解析 `原始数据/`中的文件并重建/覆盖payload，然后调用本地Excel/WPS渲染。
- `--existing-run-dir`不会调用网页登录、Playwright下载或噪声登录/下载：每个缺失文件在进入下载分支前由 `require_manual_file`抛错；噪声材料缺失也直接抛错，不调用 `run_noise_download`。来源：`generate_weekly_charts.py::download_payload`。它仍会在同一汇报日的其他运行目录中查找并复制有效缓存，属于本地操作。来源：`_reuse_previous_file`。
- 周图离线依赖：当前城市日均raw；如政策分段存在则需城市日均reviewed；上年完整同月城市日均reviewed；四站7日PM2.5日均raw；区县累计同比raw；噪声审核段和末两日raw；三个模板Excel、Excel更新脚本、WPS导出脚本及本机Excel/WPS运行环境。精确文件名由 `generate_weekly_charts.py::weekly_manual_filenames`生成。
- `national_stations.json`不是离线恢复必需文件；源码生成的手动补数说明明确如此。县区站点清单也只服务在线查询。来源：`generate_weekly_charts.py::write_manual_input_guide`、`download_payload`。
- 周图本地材料缺失/签名无效/内容范围不符时停止，不转为联网下载，并写 `生成失败.txt`；下载准备阶段失败则保留已成功文件并写 `数据准备失败.txt`。城市缺市/缺日、区县缺四县、噪声缺任一站日都会停止。四站日均允许个别站点日缺测并保留空白，但同一天四站全部无有效值会停止。来源：`weekly_preparation_status`、`city_week_payload`、`parse_county_comparison`、`validate_noise_coverage`、`build_station_week_payload`。

# 8. 给下一位 AI 的最小摘要

1. 城市逐日PM2.5/O3/AQI已经台账化，主文件是 `private/所有地市日数据更新台账.json`；能力见 `city_daily_ledger.py::merge_source/materialize`。
2. 城市台账同时保存raw/reviewed，并用明确的月度pending/completed记录控制次月10日审核刷新；见 `city_daily_ledger.py::monthly_review_refresh_required`。
3. 每日只下载统计日城市raw；历史段来自城市台账；见 `generate_daily_charts.py::build_live_payload`。
4. 城市年度Excel现在是每日五图的人工输入：D:F与程序默认值不同会生成覆盖记录并进入effective data；见 `city_daily_ledger.py::import_excel_manual_overrides/apply_excel_manual_overrides`。
5. Excel人工覆盖JSON按源码路径为 `private/所有地市日数据人工确认.json`，但审计时尚未生成；年度Excel已存在。
6. 每日五图的城市值优先链为：台账raw/reviewed物化 → 固定JSON修正 → Excel人工有效值；见 `generate_daily_charts.py::build_live_payload`。
7. 全省00—23时小时质控只生成旁证报告，不自动替换raw；诊断性剔除均值不入台账；见 `generate_daily_charts.py::assess_city_daily_with_station_hours`。
8. 每日小时热力图另用景德镇四站01时至次日07时的31小时六污染物；只在单次归档；见 `generate_daily_charts.py::parse_hourly`。
9. 当前没有空气质量站点小时长期台账，也没有站点日均长期台账。
10. 县区台账只保存景德镇四县单日PM2.5 raw，由空气质量简报写入；见 `county_daily_ledger.py::update_county_ledger`、`generate_briefing.py::run`。
11. 每周四站输入是平台直接导出的PM2.5日均值，不是小时值；见 `generate_weekly_charts.py::download_payload/parse_station_daily`。
12. 在周图自己的数据链中，城市日均、上年同月城市日均、四站日均、区县累计同比、噪声日均都只从周运行归档读取；其中本年城市日均虽另有城市长期台账，周图并不读取；`每周图表数据台账.json`是单次payload快照。
13. 每周图完全不读取城市或县区长期台账；见 `generate_weekly_charts.py::download_payload`及其导入列表。
14. 周图1、3、4从城市逐日数据计算；图5、6从四站逐日数据计算；图7从噪声逐日Ln计算；见 `calendar_values/city_week_payload/build_station_week_payload/calculate_noise_rates`。
15. 周图2直接采用平台已经计算好的区县累计浓度、优良率及同比，只重算排名；见 `generate_weekly_charts.py::parse_county_comparison`。
16. 每日已稳定下载且已有日期键解析的增量候选数据是：全省站点00—23时PM2.5和景德镇四站31小时六污染物；当前都只进运行归档；见 `generate_daily_charts.py::build_live_payload`。
17. 每周已下载但未台账化的基础观测是：城市逐日值、四站PM2.5日均、噪声逐日Ln；区县累计同比属于平台累计报表，不能等同于基础观测台账。
18. 每日正式流程无完全离线入口；每周 `--existing-run-dir`是真正不联网，但会从原始文件重建payload，不直接复用旧payload；见两个入口的 `run/main`。
19. “Excel人工剔除异常站点小时值 → 完全离线重新出图”当前最缺：可编辑的站点小时长期记录、从小时值重新生成所需城市/热力图数据的确定链、以及每日正式离线重生成入口。
20. 城市Excel人工值目前只影响每日五图；周图不读，空气质量简报也未调用Excel覆盖函数；见 `generate_daily_charts.py::build_live_payload`、`generate_briefing.py::run`、`generate_weekly_charts.py`。
