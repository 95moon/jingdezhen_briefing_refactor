# Stage 5 前置审计：一键每日/周报下载调度

## 1. 主菜单真实调用链

### [4] 一键生成每日材料

`briefing_launcher.py::main_menu → daily_full_suite → run_full_suite(include_weekly=False)`；先在当前进程执行 `ensure_air_session`（`login_portal.py --verify`，失效才调用 `run_login.ps1 -ForceLogin`），再以 `ThreadPoolExecutor(max_workers=3)` 同时启动：

|任务|子进程调用|平台/并发|失败后|
|---|---|---|---|
|文字短报|`generate_short_report_for_date → generate_recap_and_sms → generate_briefing.py --date D`；成功后 `forecast_system.py sms --reference-date R`|空气；与每日五图并发；sms只读本地回顾|整个文字短报任务排队重跑|
|每日五图|`generate_daily_charts_for_date → generate_daily_charts.py --date D --report-date R --manual-screenshot`|空气；与文字短报并发|整个每日五图任务排队重跑|
|噪声状态|`generate_noise_briefing_for_date → noise_briefing/noise_menu.py --download-only --report-date R`|省噪声；与两项空气任务并发|整个噪声任务排队重跑|

其中 `R=汇报日`、`D=R-1`。第一阶段结束后只把失败项按上述顺序串行补做；成功项不重跑。声源平台和天气/预测外部源不参与本入口。

### [5] 一键生成周报材料

`briefing_launcher.py::weekly_full_suite → run_full_suite(include_weekly=True)`：先完整执行与[4]相同的三任务并发＋失败项串行补做；只有三项最终全部成功，才进入 `generate_weekly_charts_for_date`。

周图阶段先启动 `generate_weekly_charts.py --report-date R --show-browser --download-only`；只有返回0、找到新运行目录且存在“数据准备完成.txt”，才启动第二个子进程 `generate_weekly_charts.py --existing-run-dir <本次目录>`。后者只读本次本地材料生成Excel/PNG，不登录、不开Playwright、不下载。周图数据准备内部按1→5串行处理城市日值、上年同月、四站日均、区县累计、噪声，没有并发。

## 2. 按平台列出的当前下载任务

|平台/任务|入口与函数|查询口径|本地优先；本地完整时|
|---|---|---|---|
|空气·11市日值（短报）|`generate_briefing.py::run → download_city_daily_data`|D至D，raw，新标准；月审需要时另取上月整月reviewed、新标准|写 `city_daily_ledger`，但D仍无条件下载；月审有明确完成记录则不下|
|空气·景德镇县区单日|`generate_briefing.py::run → download_county_daily_data`|D至D，十五五国控＋省控，raw|下载后写 `county_daily_ledger`；运行前不查台账，仍下载|
|空气·每日同比两表|`generate_daily_charts.py::build_live_payload → acquire_official_report`|上年同期/同月剔沙审核累计，新标准，精确起止日|每日精确缓存；命中0访问|
|空气·11市日值（五图）|同上 → `download_city_daily_data`|与短报D至D、raw、新标准完全相同；月审条件也相同|D仍无条件下载；历史来自 `city_daily_ledger`|
|空气·全省小时核验|同上 → `acquire_official_report`|D 01时至R 00时，全省国控，raw PM2.5核验|精确缓存；命中0访问|
|空气·四站31小时|同上 → `acquire_four_station_hourly_window`|D 01时至R 07时，四站六污染物raw|连续小时台账；完整0访问，缺失时安全降级下载完整窗并去重|
|空气·周图本年城市|`generate_weekly_charts.py::download_payload → prepare_city_daily_from_ledger`|日历所需范围，按raw/reviewed日期政策，之后应用JSON/Excel人工effective|`city_daily_ledger`仅补缺失连续段；完整0访问|
|空气·周图上年同月|同上 → `acquire_official_report`|上年完整同月城市逐日reviewed、旧标准|周图精确缓存；命中0访问|
|空气·周图四站日均|同上 → `prepare_station_daily_from_ledger`|最近完整周，平台官方PM2.5日均raw|`station_daily_ledger`仅补缺日；完整0访问|
|空气·周图区县累计|同上 → `acquire_official_report`|本年1月1日至周截止日，区县累计同比官方表，raw|周图精确缓存；命中0访问|
|省噪声·每日状态|`noise_menu.py::run_download_and_prepare → noise_download.py --only all`|功能区年报reviewed；站点日报本年末两日前reviewed、末两日raw、上年后续reviewed|启动时仍先访问平台；失败后才复用同汇报日完整归档|
|省噪声·周图7|`generate_weekly_charts.py::run_noise_download`|周截止日本年末两日前reviewed＋末两日raw|只复用同汇报日先前周图运行的同名完整文件；否则下载|

空气任务均读取 `private/storage_state.json`；每个下载函数各启独立Playwright Browser/Context/Page。省噪声读取 `noise_briefing/private/noise_storage_state.json`，先核验，失效才重新登录。声源平台不参与[4]/[5]；`forecast_system.py::run_sms`不取天气、不访问预测API。

## 3. 当前并发关系与判定

- **代码已证明会发生**：`briefing_launcher.py::run_full_suite`让文字短报和每日五图同时操作空气平台；两者各建独立浏览器，并同时请求完全相同的D日11市raw新标准日值及站点选择器。2026-08-30归档旁证：短报该xls为07:59:55，五图同请求xls为07:59:56。
- 未找到保存下来的[5]主控台日志，故不能仅凭归档断言07:59这次就是菜单[5]；并发关系由源码确定，时间戳只证明真实运行中出现过同请求近乎同时下载。
- **理论上安全**：两者没有共享Page、DOM、下载URL监听器或运行归档目录；`storage_state.json`在会话有效时只读，登录刷新发生在并发开始前，空气会话文件没有正常并发写。
- **存在竞争风险**：相同服务端会话并发查询/导出可能增加延迟或触发平台会话级状态干扰；URL参数虽经校验，仍不能证明平台服务端完全隔离。
- **存在竞争风险**：短报和五图会对同一 `city_daily_ledger` 执行“各自读取→下载→整文件原子替换”；无进程锁，原子替换只能防半文件，不能防旧快照覆盖新更新。
- [5]的周图在三项每日任务全部结束后才开始，故主菜单[5]内周图不与前述空气/噪声任务并发。

## 4. 重复请求清单（A完全相同；B部分重叠；C口径不同；D已消除；E仍存在）

|数据|比较结论|现状|
|---|---|---|
|同一D日11市城市日值|短报=五图：A；周图只在台账缺失时补段|E：主菜单[4]/[5]固定重复2次；`download_center`并发周图时最多可能再重叠/重复|
|上月整月11市reviewed|月度审核记录缺失时，短报=五图：A；周图按自身日历缺口补段|E：两个并发任务可能同时下载整月并双写同一审核记录|
|景德镇县区数据|短报单日日值 vs 周图区县累计同比：C|不能复用；只有短报单日下载|
|四站小时 vs 四站官方日均|C：六污染物小时热力图 vs 平台PM2.5日均|分别由小时台账/日均台账D消除各自重复，严禁互替|
|每日上年同期/同月 vs 周图上年同月|C：剔沙累计新标准 vs 城市逐日reviewed旧标准|各自精确缓存D；不能跨用|
|全省小时质控|仅每日五图|精确缓存D；无跨任务重复|
|周图四站官方日均|仅周图|日均台账D，仅补缺日|
|周图区县累计报表|仅周图|精确缓存D；不等于县区单日台账|
|噪声站点日报|每日噪声与周图均取同类报表：通常B；若R为周一，两者起止日/状态可完全相同A|E：主菜单[5]仍分别下载，只有既有同日周图文件才避免周图下载|
|噪声功能区年报|仅每日噪声|E：每日启动时不本地优先|

失败补做会重跑整个失败业务：短报会重下城市＋县区；五图的同比/小时缓存可复用，但D日城市raw仍重下；周图内部 `_download_with_retry` 只重试失败项，外部重跑时台账/精确缓存/同日旧运行会复用成功材料。

## 5. Stage1～4已经消除的重复

已本地优先：每日两份同比、全省小时质控、四站连续小时；周图本年城市日值、上年完整同月、四站官方日均、区县累计。尚未消除：短报与五图同日城市raw重复；短报县区单日每次下载；每日噪声启动即下载；每日噪声与周图噪声重叠。

## 6. download_center.py与共享写入

`download_center.py::run_parallel`固定同时启动3个空气子进程（简报/每日/周图）和1个前台噪声子进程，最大4个；各子进程内部下载串行，但跨模块空气任务没有串行约束。空气输出分日志，第一轮结束后仅失败模块串行重跑。周图进程后续还会访问省噪声平台，可能与独立噪声进程重叠。结论：**B，可抽取命令表、日志和失败项重试；现有run_parallel不适合直接复用。**

|共享文件|当前保护|本编排风险|
|---|---|---|
|空气storage_state|登录保存用临时文件＋`os.replace`，无锁；业务下载只读|主菜单低；download_center无统一登录且无并发写；外部并行登录仍有风险|
|噪声storage_state|登录器直接保存，无锁|主菜单[5]周图串行后置；download_center中独立噪声与周图可能同时核验/重登，存在覆盖风险|
|city_daily_ledger JSON|PID临时文件＋replace，无进程锁|短报/五图确定存在双写；可能丢更新/审计记录|
|county/hourly/station-daily JSON|临时文件＋replace，无进程锁|当前[4]/[5]各只有单写者；理论上独立多开才竞争|
|每日/周图官方缓存索引|PID临时文件＋replace，无进程锁|当前分属不同索引、各单写者；同模块多开可能丢索引更新|
|城市年度Excel|`.lock`独占文件锁|两个导出会串行；这是已有明确写保护|

## 7. Stage 5最小建议与风险

- **推荐以方案A为主体**：保持噪声与空气并行；在[4]/[5]第一阶段把“文字短报空气获取→每日五图空气获取”串行，周图继续后置。方案A单独只能消除并发，不能消除D日城市raw第二次下载。
- 最小Stage5再增加一个窄范围复用：第一个任务下载的“D日11市raw新标准”经校验、归档和入账后，第二个任务复制/登记同一官方源，不再请求平台；不建设通用请求系统。
- 方案B暂不做全局调度器；若还需支持 `download_center` 或多个启动器同时运行，只抽取一个轻量“按平台进程锁/队列”，空气与省噪声分别单并发。
- 方案C通用请求级去重器暂不需要；真实完全重复目前集中在D日城市raw，噪声仅在周一可能完全等价，专项复用足够。
- **P1**：文字短报/五图空气并发和同日城市raw双下载；无锁双写city台账；download_center空气三并发及潜在噪声双会话。
- **P2**：失败任务整模块重跑造成部分重复；多浏览器、多次站点清单查询和冗长并行日志。
- **P0：未发现已被源码或日志证明的错误业务值/正式文件覆盖事件。** 台账旧快照覆盖属于P1风险，尚无本次审计证据证明已改变结果。
- 不应修改：每日/周图公式与口径、raw/reviewed政策、effective人工优先级、四站小时/日均规则、区县累计规则、噪声规则、预测模型、Stage1～4台账与缓存语义。
