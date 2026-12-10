# 全项目统一平台下载调度实施报告

## 1. 新增与修改文件

- 新增 `platform_access_lock.py`：空气、省噪声、声源三个独立的跨进程互斥边界。
- 修改 `generate_briefing.py`、`generate_daily_charts.py`、`generate_weekly_charts.py`、`login_portal.py`：接入空气平台锁。
- 修改 `noise_briefing/noise_download.py`、`noise_briefing/noise_login.py`：接入省噪声平台锁。
- 修改 `noise_briefing/source_noise_login.py`：声源登录、查询和导出共用一个加锁会话；`source_noise_download.py` 通过该会话自动受控。
- 修改 `chart_runtime/noise_calendar_builder/download_noise_rate_samples.py`：省噪声专项抽样入口也遵守同一平台锁。
- 新增 `test_platform_access_lock.py`、`test_platform_download_scheduling.py`；加强 `test_daily_charts.py`、`test_weekly_charts.py` 的离线断言。
- `briefing_launcher.py`、`download_center.py` 的菜单、子进程、日志、重试和业务编排未改。

## 2. 平台锁实现

- `platform_access_lock.py::platform_access` 使用稳定锁文件作为标识，Windows 用标准库 `msvcrt.locking` 的操作系统字节锁；非Windows兼容 `fcntl.flock`。
- 同一进程另有每平台 `threading.RLock`，因此线程和进程两层都严格互斥；同一线程嵌套调用可重入。
- 三把锁文件分别为 `private/platform_access_locks/air.lock`、`provincial_noise.lock`、`source_noise.lock`，互不阻塞。
- 最长等待默认900秒；竞争超过0.5秒才提示“等待”，获得和释放均有简短日志。
- 锁文件可以长期存在；是否占用由操作系统锁决定，不以文件存在判断，因此不是易残留的“创建文件即忙”方案。
- 正常返回、Python异常、下载失败、KeyboardInterrupt等均由上下文管理器释放；进程被强制终止时操作系统自动释放句柄锁。

## 3. 空气平台入口

- `login_portal.py::main`：会话验证、强制登录及 `storage_state.json` 更新均在空气锁内。
- `generate_briefing.py::download_city_daily_data`、`download_county_daily_data`：城市/区县查询和导出完整会话加锁。
- `generate_daily_charts.py::download_text_report`：同比、小时、站点日均、区县累计等实际网页查询/导出加锁。
- `generate_weekly_charts.py::load_county_comparison_stations`：区县站点清单浏览器会话加锁；其余周图空气下载复用上述加锁函数。
- `forecast_system.py::prepare_evening_pollution_context` 的空气链复用上述城市日值和小时报表函数，自动进入同一空气锁；天气网站不属于这三类业务平台。
- 本地缓存命中时不会调用下载函数，因此不会申请空气锁。

## 4. 省噪声与声源入口

- `noise_briefing/noise_login.py::main`：verify、登录和 `noise_storage_state.json` 更新在省噪声锁内。
- `noise_briefing/noise_download.py::main`：一次任务的 Browser/Context/Page、所有查询、备用实时接口和导出作为完整省噪声平台段。
- 周图噪声下载通过该子进程入口；缓存命中、不启动下载器时不申请锁。
- `noise_briefing/source_noise_login.py::authenticated_source_context`：声源验证码登录、同一Context内查询/下载直到关闭均在声源锁内。
- 声源登录入口和专项下载入口都复用该上下文，不会出现两个声源浏览器同时访问。

## 5. 正式编排前后

- `[4]` 修改前：短报空气、每日五图空气、省噪声可同时进入平台；修改后：三个任务仍并发启动，但两条空气链排队，省噪声可与空气并行。
- `[5]` 每日三项和失败重试规则未变；仍仅在三项最终全部成功后运行周图，周图数据准备按实际平台分别受锁，`--existing-run-dir` 阶段纯本地。
- `download_center.py` 仍同时启动三个空气子进程和噪声子进程；三个空气子进程在底层空气锁处串行，省噪声可并行，原日志和返回码结构保留。
- 登录刷新与正式下载使用同一平台锁，写入storage state时不会有另一个同平台浏览器同时读取旧状态执行下载。

## 6. 离线与业务结果

- `generate_daily_charts.py --ledger-only` 不调用任何加锁下载函数；测试设置“申请平台锁即失败”后仍通过。
- `generate_weekly_charts.py --existing-run-dir` 同样不申请平台锁、不登录、不启动Playwright、不下载。
- 未修改 city/county/station hourly/station daily 台账源码、raw/reviewed/effective、人工Excel、缓存键或change_history。
- 未修改污染物、排名、审核切换、小时窗口、噪声统计、预测模型、Excel/PNG渲染和任何业务数据来源。
- 本次允许原有完全相同请求先后各下载一次；只消除同平台并发，没有增加请求级去重系统。
- 每日、周图、短报、预测和噪声既有结果测试全部保持一致；变化仅为平台进入顺序、等待和三行内锁日志。

## 7. 测试结果

- 新增跨进程测试覆盖：2/3个空气任务最大并发=1；2个省噪声=1；2个声源=1；三平台可同时各进入1个。
- 覆盖登录与下载共用空气边界、持锁异常释放、持锁进程被终止后无永久死锁、同线程嵌套与多线程互斥。
- 覆盖 `[4]` 三任务结果不变且空气串行/噪声并行；`[5]` 每日全部成功后才运行周图；`download_center` 子进程结构下空气仍串行。
- 全量 `unittest discover`：284项通过，0失败；所有项目Python文件 `py_compile` 通过。
- 未修改Node或PowerShell文件，因此无需新增对应语法检查；测试全程未访问真实业务平台。

## 8. 尚存风险

- 操作系统锁只约束接入本模块的项目Python入口，用户手工浏览器和未来未接入的新下载脚本不受控。
- 等待超过900秒会明确失败，不会无限挂起；超时后需判断前一任务是平台缓慢还是确实卡住。
- 同日城市raw等原有重复请求仍可能串行发生，这是本次明确保留的范围边界。
