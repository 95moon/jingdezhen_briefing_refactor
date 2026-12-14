# 开发修改日志

记录已实施的代码、结构和文档变更，最新记录置顶。历史记录中的文件路径和菜单编号可能是当时状态；当前使用方法以根目录README及实际菜单为准。

## 2026-11-01 - 重构副本第十六批：全省站点小时交叉质控拆分

- 新增 `business/air_quality/station_daily_quality.py`，承接站点名单检查、小时尖峰提示、站点小时均值、城市日值复算和交叉核对；每日五图保留旧函数入口，仍负责读 XLS。
- 保留原自然日交叉校验窗口：统计日01时至次日00时；每站至少20个有效值；日均差值容差1.0；尖峰阈值及“不自动删除、不阻止出图”规则均未调整。
- 赣州尖峰案例完整报告与原实现逐字段相同；正常数据、尖峰、站点顺序及重复清单测试新增5项，相关离线回归共31项通过。旧入口签名与6个阈值常量一致。
- 完整每日五图导入受环境缺少 `xlrd`、`PIL` 限制；无平台、下载、Excel/WPS、Node.js、PowerShell、浏览器或出图操作。详见[第十六批记录](refactor/BATCH16_RECORD.md)。
- 本批仅修改 `codex/refactor` 副本，已提交并推送；旧学习项目未改。

## 2026-11-01 - 重构副本第十五批：城市日值质控规则拆分

- 新增 `business/air_quality/daily_quality.py`，承接经确认的城市日值人工修正与PM2.5/O3/AQI稳健异常上升筛查；每日五图旧入口继续保留。
- 保留质控阈值、14日历史窗、最少7条历史、原值一致性检查、报警字段和人工放行行为。原函数与新模块在模拟数据下的完整质控报告、修正审计和最终值一致。
- 新增城市质控测试4项，并复跑前批 payload、官方输入、缓存和台账测试，共26项通过；语法检查和 `git diff --check` 通过。
- 完整每日图测试受环境缺少 `xlrd`、`PIL` 限制，未运行真实出图或平台操作。详见[第十五批记录](refactor/BATCH15_RECORD.md)。
- 本批只在 `codex/refactor` 重构副本修改，已提交并推送；旧学习项目未改。

## 2026-11-01 - 重构副本第十四批：每日五图 payload 组装拆分

- 新增 `business/air_quality/daily_payload.py`，承接准备好数据到每日五图 payload 的组装；`generate_daily_charts.py` 保留原函数签名并通过显式依赖调用新模块。
- 未改变人工修正、质控放行、年度/月度/单日统计、PM2.5差值或 payload 字段；未改下载、登录、Excel/图片导出顺序。
- payload 专项测试1项与第十三批21项回归通过，共22项；语法和差异检查通过。
- 完整每日图导入受环境缺少 `xlrd`、`PIL` 限制，未运行正式流程；没有平台、下载、Node.js、PowerShell、Excel/WPS、浏览器或出图操作。详见[第十四批记录](refactor/BATCH14_RECORD.md)。
- 本批只在 `codex/refactor` 工作副本修改，已提交并推送；旧学习项目未改。

## 2026-11-01 - 重构副本第十三批：每日五图官方输入模块拆分

- 新增 `data_sources/air_quality/daily_official_validators.py` 和 `station_hourly_ledger.py`，承接官方报表校验与四站小时台账；根目录旧文件保留兼容入口。
- 离线材料准备改为直接依赖新的空气质量输入模块；未改变31小时窗口、污染物顺序、人工动作、校验规则或下载行为。
- 8个校验定义、38个小时台账定义与拆分前语法树一致；空气质量输入兼容、缓存和台账回归共21项通过。
- 因缺少 `xlrd`，完整每日/每周图集成测试未运行；没有真实平台、下载、Node.js、PowerShell、Excel/WPS、浏览器或出图操作。详见[第十三批记录](refactor/BATCH13_RECORD.md)。
- 本批只在 `codex/refactor` 工作副本修改，已提交并推送；旧学习项目未改。

## 2026-11-01 - 重构副本第十二批：官方报表缓存模块拆分

- 新增 `data_sources/air_quality/official_report_cache.py`，承接官方 XLS 识别、缓存索引、摘要、缓存校验、人工/长期缓存/历史归档/下载顺序和审计状态；`official_report_cache.py` 保留兼容入口。
- 未改变每日五图、每周七图的缓存请求键、文件校验、来源优先级、下载回调和返回状态。
- 13个缓存定义与拆分前语法树一致；缓存专项3项和台账回归15项通过，语法检查和差异检查通过。
- 因缺少 `xlrd`，完整业务集成测试未运行；没有真实平台、下载、Node.js、PowerShell、Excel/WPS、浏览器或出图操作。详见[第十二批记录](refactor/BATCH12_RECORD.md)。
- 仅在 `codex/refactor` 工作副本修改；未改旧学习项目，未提交或推送。

## 2026-11-01 - 重构副本第十一批：每日五图离线材料准备拆分

- 新增 `data_sources/air_quality/daily_ledger_materials.py`，承接本地城市台账、人工 Excel、官方报表缓存和四站小时台账的离线材料准备；`daily_ledger_only.py` 保留兼容入口。
- 未改变每日五图在线流程、缓存查询参数、人工规则或统计口径；旧导入名称继续可用。
- 第十批15项台账检查在本批后仍通过；三个迁出函数与原实现语法树一致；兼容入口、语法检查和差异检查通过。
- 因环境缺少 `xlrd`，完整每日图集成测试仍未完成；没有真实 Excel、平台、Node.js、PowerShell、浏览器或出图操作。详见[第十一批记录](refactor/BATCH11_RECORD.md)。
- 仅在 `codex/refactor` 工作副本修改；未改旧学习项目，未提交或推送。

## 2026-11-01 - 重构副本第十批：城市日值台账文件接口拆分

- 新增 `data_sources/air_quality/city_daily_ledger_storage.py`，承接城市日值台账 JSON 读写、人工修正文件读取以及 Node.js/Excel 导入导出；`city_daily_ledger.py` 变为兼容入口。
- 每日图、每周图、简报和离线台账仍从 `city_daily_ledger` 导入旧函数名，未改调用者、台账字段、人工规则或统计口径。
- 第九批14项检查在拆分后扩展为15项并通过；四个未改变的存储函数与拆分前语法树一致；三个Python文件通过语法检查，`git diff --check`通过。
- 完整每日图集成测试仍受环境缺少 `xlrd` 限制；没有启动 Node.js、Excel/WPS、PowerShell、平台登录、下载或正式出图。详见[第十批记录](refactor/BATCH10_RECORD.md)。
- 仅在 `codex/refactor` 工作副本修改；未改旧学习项目，未提交或推送，未切换正式入口。

## 2026-10-30 - 重构副本第九批：城市日值台账规则拆分

- 新增 `business/air_quality/city_daily_ledger_rules.py`，承接城市日值台账结构、原始/审核记录合并、月审状态、有效值选择和人工修正规则；`city_daily_ledger.py` 保留原调用入口及JSON/Node.js/Excel文件接口。
- 保留台账字段、值的优先顺序、审核时间、人工修正范围、旧函数参数和错误行为。十个迁出函数与修改前Git版本的语法树一致；四个业务调用者引用的旧名称仍可在兼容模块中找到。
- 修改前的本批检查11项通过；修改后扩展为14项并通过，覆盖规则模块、文件接口和已有台账用例。三处Python文件语法检查及 `git diff --check` 通过。
- 每日图等完整模块导入和每日集成测试因当前环境缺少 `xlrd` 未运行成功；没有登录、下载、操作Excel/WPS或运行正式出图。详见[第九批记录](refactor/BATCH09_RECORD.md)。
- 仅在 `codex/refactor` 工作副本修改；未改旧学习项目，未提交或推送，未切换正式入口。

## 2026-10-29 - 为Gitee独立重构分支整理源码快照

- 在重构源码目录接续原提交历史，保留旧main和学习修改，准备codex/refactor独立分支；本条只记录准备动作，不预先声明推送成功。
- 已识别的天气服务密钥从forecast_system.py移除，改由本机WEATHER_DAILY_API_KEY环境变量提供；未设置时为空。原学习源码及受限恢复件不改，未调用天气服务验证。
- 新增REFACTOR_STATUS.md、源码专用AGENTS.md和docs/refactor中的阶段说明；修正本日志中阶段记录链接，使其在分支内可阅读。新上传文件不包含台账、会话、模型、缓存、备份包或检查结果中的业务数据。
- 第八批185项局部对照和10个纯模块导入是此前已完成的验证。本次另检查环境变量读取、完整源码语法、待提交文件及密钥候选，不宣称重新运行完整业务或全项目测试。

## 2026-10-29 - 重构副本第八批：数字日期与小时数据成组拆分

- 新增data_sources/air_pollutants/value_parsing.py、hourly_reports.py及business/air_quality/hourly_statistics.py；只修改generate_briefing.py与generate_daily_charts.py选中的读取/解析入口，保留旧函数名、参数与输出，不改模型。
- 分开严格纯数值与带标记数字，迁出31小时解析、当日站点记录、城市小时均值和O3连续窗口计算；旧入口保留文件读取和先存质控再汇总的顺序，参数无效不先读文件。
- 修改前183项基线、迁移后同组检查通过；新增两项质控检查直接对照恢复函数，最终185项精确对照通过。10个纯模块/包入口正常导入通过，未导入完整旧业务模块。详见[第八批记录](refactor/BATCH08_RECORD.md)。
- 测试命令：Python -X utf8 -I -S -B运行safety/run_air_input_bundle_checks.py baseline，再candidate --baseline-run指定原基线。没有平台、Office、模型或出图操作，不宣称全流程和预测效果通过。
- 学习项目不改，未提交或推送；上述三个新模块需与修改后的旧文件一起保留，未切换正式入口。

## 2026-10-29 - 重构副本第七批：年/月同期剔沙报表解析

- 将_filled_parent_headers和parse_dust_accumulation主体迁入已有data_sources/air_pollutants/report_parsing.py，保留旧入口、读取方式、地区集合、数字解释、错误类型和调用位置。未新增业务模块，不修改来源选择、沙尘处理或统计规则。
- 修改前后112项检查通过：既有87项，加25项同期报表规则与历史参考值检查；另两份历史报表解析保持一致。年、月归档11市参考值均与同次出图数据相符，省行不直接按报表行比较。
- 测试：Python -X utf8 -I -S -B运行safety/run_dust_report_checks.py baseline，再candidate --baseline-run指定前次结果。详见[第七批记录](refactor/BATCH07_RECORD.md)。
- 只检查选定函数和纯解析模块，未运行完整业务模块导入、出图、真实平台或全项目测试；不提交或推送，旧学习项目不改，原兼容入口继续保留。

## 2026-10-28 - 重构副本第六批：独立大气污染物报表解析

- 新增data_sources/air_pollutants/report_parsing.py及包入口，分离表头文字、表头/列定位和城市日表合并；generate_daily_charts.py保留四个兼容函数。文件读取、日期和数值解析仍用原入口传入的方法，不改变后文件整条覆盖前文件的规则。
- 修改前后均通过24项解析、18项单日、27项累计、18项周统计检查，另两份历史报表的完整解析一致；其他五图语句和现有业务计算模块不改。
- 测试：Python -X utf8 -I -S -B运行safety/run_report_parser_checks.py baseline，再candidate --baseline-run指定前次结果。详见[第六批记录](refactor/BATCH06_RECORD.md)。
- 未导入整份旧业务模块或验证完整出图，未访问平台、训练、commit或push。学习项目不改；周图仍通过旧兼容入口访问，尚未消除全部旧依赖。

## 2026-10-28 - 重构副本第五批：单日城市对比整理

- 将generate_daily_charts.py中的build_daily_rows主体移入已有business/air_quality/city_comparison.py的build_daily_city_rows，保留原入口。没有新增业务文件，没有改排名、修正、台账或出图逻辑。
- 同次五图归档的原始XLS与保存结果匹配。修改前、后各通过18项单日检查和18项周统计检查；源码结构确认共享模块原周计算及五图其他语句不变，保留原错误类型和缺字段行为。
- 固定测试：Python -X utf8 -I -S -B运行safety/run_daily_city_checks.py baseline，再candidate --baseline-run指定前次结果；详细证据见[第五批记录](refactor/BATCH05_RECORD.md)。
- 未运行完整模块导入、实际出图、平台操作或全项目测试；学习项目不改，未commit或push，无正式运行目录切换。

## 2026-10-28 - 重构副本第四批：分离城市累计计算

- 范围仅限重构副本；原jingdezhen_briefing_login学习项目、正式业务材料和第一批恢复件不改。
- 新增business/air_quality/accumulation.py，承担年/月累计PM2.5、同比、优良率、污染天数及省级汇总；generate_daily_charts.py保留原函数入口和辅助函数，转调新模块，原统计、错误文字和调用位置保持。
- 先以历史快照和五图归档同期报表核对月累计12行，再执行相同27项修改前后检查，全部通过；原文件其余语句结构一致，输入不变。日值快照来自同日周图另一运行，不能当成完整五图重放。
- 测试：Python -X utf8 -I -S -B运行试验根目录safety/run_accumulation_checks.py baseline，再以candidate及--baseline-run指定前次结果；证据见[第四批记录](refactor/BATCH04_RECORD.md)。
- 未运行完整业务、Office/Node出图或全项目测试，未访问平台、训练模型、提交或推送；全年历史累计尚未重现。
- 兼容：保留旧函数名、参数和错误类型，无正式目录切换；新文件与修改版generate_daily_charts.py需一起保留。第三批城市对比模块不变。

## 2026-10-27 - 补充面向使用者的项目说明和精简工作流

- 原因：项目使用者尚不理解模块关系，需要先认识业务流程，再判断哪些功能保留或精简。
- 基于提交 `6c0b772` 阅读实际入口、菜单、主要模块调用及现有文档，新增 `guides/从零看懂项目与精简工作流.md`，并接入首页和文档导航。
- 明确文字短报仍使用预测模块、周图复用每日图模块与省噪声能力、`test_bailian_vision.py` 是运行依赖；精简候选与已完成变更分开记录。
- 修正首页噪声日报过期操作说明：当前为下载和刷新达标台账、人工填声源、再运行功能2出图；补同步是功能3，旧声源工具位于A菜单。全套任务中的噪声准备也不等于完成正式三图。
- 本轮仅改文档；验证范围为源码对照、修改文档的本地链接检查及 `git diff --check`。未运行业务测试、平台下载、付费接口、重训或真实出图；既有历史测试结果不作为本轮验证结果。
- 未删除代码、接口、Git分支或业务数据；未提交、推送。新文档是入门及初步梳理，不是完整接口审计，其他旧说明需后续按模块继续核对。

## 2026-10-25 - 合并启动入口，整理测试和历史文档

### 修改原因

根目录有72个普通文件、10个BAT启动文件，日常入口、开发工具、测试和阶段报告混在一起；部分BAT仅重复调用主菜单已有功能，旧预测初始化脚本还写死了个人桌面路径，容易被误用。

### 实际修改

- 根目录保留 `START_HERE.bat`（安装/修复）和 `START_BRIEFING.bat`（日常主菜单），根目录文件由72个减为38个，BAT由10个减为2个。
- 新增 `tools/MAINTENANCE.bat`，合并登录、下载、噪声菜单、调试预览、17时预测、重训、Jupyter、EXE打包和测试入口；重新训练前增加确认，维护菜单支持只检查路径的 `--check` 参数。
- 移除已合并的7个重复BAT工作副本：`START_LOGIN.bat`、`START_DOWNLOAD_CENTER.bat`、`START_NOISE.bat`、`START_DEBUG_PREVIEW.bat`、`START_FORECAST.bat`、`RETRAIN_AFTER_IMPORT.bat`、`build_daily_briefing_lite_exe.bat`。原内容保留于Git提交 `07fa0b4`。
- 将含个人绝对路径的旧 `SETUP_FORECAST.bat` 原样移为 `tools/legacy/SETUP_FORECAST.bat.txt`，仅供历史参考。
- 修改 `briefing_launcher.py::download_center`、`noise_briefing`，通过现有 `run_python` 直接调用Python模块；删除不再使用的 `run_batch`，避免依赖已合并BAT。
- 修改 `START_HERE.bat`：保持既有依赖安装步骤，完成后打开日常主菜单；Jupyter调试改从维护菜单功能7进入。
- 将16个真正的自动化测试模块移入 `tests/`，调整其中定位项目根目录的路径；在 `tests/test_briefing.py` 增加2个直接模块启动的回归用例。`test_bailian_vision.py` 实际是预测运行依赖，保留原位置。
- 将9份阶段报告原样移入 `docs/history/`；精简版使用说明移入 `文档/`。历史报告中的旧路径保留为当时快照。
- 更新 `generate_briefing.py`、`forecast_system.py`、`noise_briefing/noise_login.py`、`noise_download.py` 中指向旧入口的提示；更新README、目录说明、技术说明及相关AI维护上下文。
- 在 `.gitignore` 补充根目录精简版EXE及PyInstaller规格文件规则，避免打包产物进入源码提交。

### 文档统一归档（同日补充）

- 需求：说明、展示材料和日志仍分散，需要一个文档说明入口。
- 将原 `文档/` 中的当前说明和根目录 `项目目录说明.md` 集中到 `docs/guides/`；旧离线测试记录及本次整理记录归入 `docs/history/`。
- 将介绍PPT和8张逐页预览移入 `docs/presentations/`，逐文件SHA-256核对一致，未编辑演示内容。
- 将本日志从 `docs/ai_context/CHANGELOG.md` 提升到 `docs/CHANGELOG.md`，避免埋在维护上下文中；首页顶部直接链接文档导航、开发日志和目录说明。
- 新增 `docs/README.md`，说明每份文档用途、阅读顺序及历史资料边界；同步移动文档的相对链接和当前结构说明。
- `requirements*.txt` 保留根目录供安装脚本使用；`提示词模板/` 为程序运行资源，保留路径。模块旁的README仍就地解释各模块，文档导航统一链接。
- 本补充不改运行代码；检查了代码对迁移文档的引用、文档链接、历史报告内容和展示文件哈希，以及主菜单/维护入口。
- 本次仍未提交或推送，不把尚未进行的新电脑部署或在线业务运行记为已验证。

### 日志和说明入口

- 本文件作为持续维护的开发修改日志，最新记录置顶；保留已有历史记录，不追补未经核实的开发过程。
- 根目录README和目录说明增加日志链接；[本次详细整理记录](history/项目整理记录_2026-10-25.md)保存目录统计、新旧入口对照和迁移说明。
- `docs/ai_context/MODIFICATION_GUIDE.md`补充后续记录约定：每次开发同步记录日期、原因、变更、验证和兼容影响，明确区分计划、已实现和已验证结果。

### 验证结果

- 整理前运行完整已有测试：288个通过；整理后运行 `python -m unittest discover -s tests -t . -p "test_*.py" -q`：290个通过。
- 从项目目录以外实际启动 `START_BRIEFING.bat`，打开菜单后选择退出，返回0。
- 从项目目录以外实际启动维护菜单并退出，返回0；`tools/MAINTENANCE.bat --check`通过。
- 对移动后的报告、旧初始化脚本文本与Git原文核对一致；测试迁移仅涉及项目路径调整及新增2个回归用例。
- 本轮日志完善仅修改Markdown说明，并检查链接、日志位置和空白错误；未因此重复运行业务测试。

### 影响范围和迁移提醒

- 日常功能仍通过统一主菜单进入；安装完成后的默认界面由Jupyter变为日常主菜单。
- 如有桌面快捷方式或计划任务引用被合并的BAT，需要更新为新入口或对应Python命令。
- 本次未修改污染物计算、raw/reviewed策略、噪声统计、预测算法、模板、业务数据和已有成果目录。
- 本次未进行真实平台下载、重训、打包、依赖重装或新电脑完整部署测试；从源码部署仍需另行准备运行组件、凭据、模型和业务数据。
- 完成本记录时，代码和文档修改仍在本地工作区，尚未暂存、提交或推送；`07fa0b4`是整理前基线，不是本次整理提交号。

## 2026-08-19 - 每日图上年同期优良率统一改用新标准

- 原口径：每日图本年、本月累计值使用新标准城市日均数据计算，但2025年同期和同月的PM2.5、优良率取旧标准剔沙审核报表，属于新旧标准混合同比。
- 修改内容：上年同期和上年同月仍分别下载剔沙审核累计报表，以保留剔除沙尘后的历史PM2.5口径；两份下载的 `NsType` 均由旧标准 `1` 改为新标准 `2`，文件名、计算审计、数据来源说明和错误提示同步标为“新标准”。旧标准同期优良率不再下载或使用。
- 计算方式：本年、本月累计仍由新标准城市日均数据按 `AQI>0 且 AQI<=100` 的优良天数除以区间自然天数计算；2025年同期和同月优良率直接读取对应新标准剔沙审核报表的本期值。年同期与月同期统计区间不同，因此仍需分别下载两份报表。
- 验证结果：Python编译和每日图专项25项测试通过。当前空气平台登录会话已失效，尚未完成2025年新标准剔沙报表的在线数值对照；重新登录后的首次正式生成需人工核对下载文件中的评价标准和优良率。

## 2026-08-15 - 撤回全量WPS试验并恢复稳定混合渲染

- 用户反馈：将每日五图、噪声日报和周报主流程全部切换为WPS后，每日PM2.5/O3排名图出现纵轴标题与刻度重叠、“景德镇市”被省略等版式退化，整体效果不如原Microsoft Excel输出，要求退回。
- 实际修改：`generate_daily_charts.py`、`chart_runtime/update_excel_native.ps1`、`briefing_launcher.py` 恢复由Microsoft Excel更新和导出每日五图；`noise_briefing/noise_generate.py`、`update_noise_template.ps1` 恢复Excel COM、EXCEL.EXE单进程安全收尾和Excel日志；`generate_weekly_charts.py`、`chart_runtime/update_weekly_excel_native.ps1` 恢复Excel主更新器和公式填充，并保留独立WPS导出边界。
- 最终边界：每日五图和噪声日报全部由Microsoft Excel生成；周报由Microsoft Excel完成三个模板的数据写入、计算、保存及第2、5、7图导出，第1张日历图继续由独立WPS进程保留用户确认的混合字体粗体效果，第3、4、6图继续由WPS/KET读取最终XLSX的正式ChartObject，以保留Excel会丢失的负值反转色。没有扩大WPS使用范围。
- 实测结果：使用2026-08-15现有真实归档离线重生成每日五图、噪声日报三图和周报七图均成功；每日两张排名图纵轴和完整城市名恢复正常；周噪声Python/Excel四区核对差值均为0；所有Excel/WPS进程正常退出。PowerShell语法、Python编译以及周图/噪声51项测试通过。

## 2026-08-12 - 将预测日常归档收敛为两个入口

- 问题现象：同一发布日期下并列出现 `前一日17时预测`、`当日正式预测`、`预测发布材料`、`预测版本`、根层 `forecast_result.json` 和 `前一日17时预测结果.json`；两个正式入口内部又直接堆放时间戳批次。人读发布结果与不可覆盖issue、模型输入、天气原始证据和兼容快捷文件混在日常简报归档中，日常打开不方便。
- 实际修改文件/函数：修改 `forecast_system.py` 的归档常量、`forecast_ledger_path`、`forecast_run_directory`、`save_immutable_issue`、`load_evening_base_issue`、`find_issues`、`daily_release_result_path`、`archive_weather_forecast`、`archived_weather_for_preview`、`run_evening`、`run_daily_release`；修改 `forecast_backtest.py::archived_weather_replay/published_forecast_comparison`；扩展 `test_forecast_exports.py`。
- 修改内容：`每日简报归档/<D>/` 的预测相关日常入口固定为 `前一日17时预测/` 和 `当日正式预测/`。前者直接放17时三日结果、汇总和AI固定提示词；后者直接放当日复核/发布结果、昨日核验、汇总、AI提示词及三日/七日天气图。时间批次、污染输入、天气原始证据和preview转入 `forecast_data/运行记录/<D>/<issue_type>/<stamp>/`；不可覆盖issue转入 `forecast_data/issue_archive/<D>/`；预测/天气长期CSV转入 `forecast_data/ledgers/`。新运行不再在日期根层写兼容JSON或新增 `预测发布材料/预测版本`。
- 历史兼容与整理：读取逻辑仍兼容旧 `预测版本`、旧日期根层JSON及旧时间目录。已将2026-08-11、2026-08-12的正式issue、全部成功/失败运行证据和长期CSV按新结构迁移并逐文件哈希核对；旧兼容快捷文件和原 `预测发布材料`另存 `forecast_data/旧版归档/`，未丢失。日期根层的短报、下载数据等非预测成果未移动。
- 修改原因与影响：只调整文件归档职责和用户打开路径，不改变模型、lag/rolling特征、污染/天气输入、AQI反算、预测值、区间、核验或回测规则。`evening_base`与`daily_release`继续不可互相覆盖，旧记录仍可用于次日发布和回测。
- 验证结果：预测专项54项测试通过，项目全量164项测试通过，Python编译通过；实际读取成功定位8月11/12内部base、release和验证台账；两个日期根层的预测相关条目均只剩上述两个中文目录。

## 2026-08-12 - 修正声源平台预登录并统一单次任务认证Context

- 原问题：顶层“登录所有平台”会提前执行声源账号+验证码登录，但该登录状态无法被后续独立Python进程复用；正式 `source_noise_download.py` 随后仍会再次登录，产生无意义验证码并可能替换用户手工网页的服务器Session。
- 诊断证据：旧/新 `source_storage_state` 均不能恢复完整业务页；同一 `user_data_dir` 的persistent context在关闭Python后重新启动仍跳回登录页；同一个已认证BrowserContext内多个Page可正常工作。遗留 `source_storage_state.json` 当前源码不使用。
- 实际修改文件/函数：修改 `briefing_launcher.py::login_center`、`noise_briefing/source_noise_login.py::main`，新增 `authenticated_source_context`，修改 `noise_briefing/source_noise_download.py::main`、`noise_briefing/noise_menu.py::download_source_data`；扩展 `test_briefing.py`、`test_noise_pipeline.py`；同步更新 `AI_CONTEXT.md`、`MODIFICATION_GUIDE.md`、`DATA_FLOW.md`、`FUNCTION_MODULES.md`、`CURRENT_STATUS.md`、`TECH_STACK.md`、`PROJECT_OVERVIEW.md`。
- 修改内容：“登录可跨运行复用的平台”只登录空气与省噪声，声源显示为“按需登录（本次未执行）”，单独声源登录测试入口保留。正式声源下载继续读取 `source_noise_credentials.json` 的DPAPI凭据，通过 `authenticated_source_context` 建立一次Browser/Context/Page、调用一次 `login()`，随后在同一Context完成Excel导出并统一关闭；后续网页/音频能力可接收同一context/page。没有接入或删除 `source_storage_state.json`。
- 用户网页影响：程序不再通过统一登录做无意义声源登录，也不在同一任务内重复登录；真正开始新的声源任务仍可能因平台服务器机制使用户手工旧页面失效，代码只明确提示，不能阻止服务器Session替换。
- 是否改变业务规则/数据流：不改变噪声统计规则、Excel字段、JSON/TXT结构、模板和三图内容；仅把声源认证生命周期明确为“任务启动按需登录一次 -> Context内复用 -> 任务结束关闭”。空气和省噪声storage state不受影响。
- 验证结果：Python编译通过；`test_noise_pipeline.py`与`test_briefing.py`共44项测试通过，新增覆盖统一登录跳过声源、认证Context只登录一次且第二Page不再登录、正式下载复用同一context/page。使用2026-08-12完整归档离线重生成Excel和三张PNG成功。在线功能3在进入声源前被省噪声人工验证码阻断；单独声源正式入口确认只建立一次认证Context，但验证码连续误识别后转人工输入，非交互测试未完成在线Excel导出，因此在线成功仍需下一次人工运行确认。

## 2026-08-12 - 修复每日小时热力图带标值未剔除

- 问题现象：平台四国控站小时报表中的 `526(H)`、`18.6(TSL)`、`5(PM)` 等带标值被去掉括号标记后当作普通数值，进入每日小时热力图的 payload、最终Excel和PNG。
- 根本原因：`generate_daily_charts.py::parse_hourly` 误用了宽松的 `parse_flagged_number`；该函数会用正则提取带标文本中的数字。同时，Excel原生更新链在模板计算后使用Python payload覆盖小时结果区，因而绕过了模板对非纯数值的原有过滤效果。
- 实际修改文件/函数：修改 `generate_daily_charts.py::parse_hourly`，新增仅供每日小时热力图使用的 `parse_hourly_heatmap_number`；扩展 `test_daily_charts.py`。
- 修改内容：小时热力图只接受数值单元格或可整体转换的纯数字文本；任何包含平台括号标记的值均转为空白。不修改通用 `parse_flagged_number`，避免改变累计报表、周图、预测临时状态等其他现有口径。
- 影响核查：按用户确认的正式使用起点，2026-08-05至2026-08-12共8张正式小时热力图均存在带标值进入，合计63个图表单元格；历史成品本次未自动覆盖。
- 业务规则/数据流/其他功能：恢复每日小时热力图“带标值剔除”质控规则；不改变下载、年/月累计、排名、模板、预测、每周图或噪声链路。
- 验证结果：新增严格解析器和31小时完整payload回归测试；使用2026-08-12正式原始小时报表复核，20个带标值全部留空，其中 `526(H)` 和 `18.6(TSL)` 不再进入payload；每日图专项21项测试通过。

## 2026-08-12 - 整理预测发布材料并生成三日展开/七日概览天气图

- 问题现象：`daily_release` 把预测文本、核验、汇总和预测自己的 `归档清单.json` 直接写入 `每日简报归档/<D>/` 根层，与简报/短报材料混放；原 `今日简报AI输入.txt` 又逐日抄录七天天气，出现摄氏温度和风速换算后的长小数、Python列表/元组括号，且“与昨晚变化”容易被误解为模型准确率评价，整体不适合日常人工发布校核。
- 根本原因：`run_daily_release` 将日级根目录直接作为人读结果目录；`write_daily_ai_input` 同时承担发布结果、天气转录和AI提示词三种职责；Weather.com留证链只保存整个预报区和逐日湿度卡片，没有形成用户实际需要的“未来三日展开详情”和“未来七日折叠概览”两张发布图片。
- 实际修改文件/函数：修改 `forecast_system.py` 的 `capture_weather`、`copy_weather_humidity_evidence`、`archive_weather_forecast`、`compare_release_to_base`、`run_evening`、`run_daily_release`；新增 `_stack_png_cards`、`release_comparison_lines`、`release_revision_recommendation`、`write_daily_release_report`、`write_briefing_ai_prompt`、`copy_weather_publication_images`；扩展 `test_forecast_exports.py`。
- 修改内容：正式base/release在 `每日简报归档/<D>/预测发布材料/` 集中提供预测汇总TXT/CSV、`今日预测复核与发布结果.txt`、`简报AI固定提示词.txt`、`未来三天天气详情.png`、`未来七天天气概览.png`及预测清单。天气图直接组合同次Weather.com卡片：三日图展开白天/夜间详情，七日图保持折叠；固定请求公制页面，显示℃和km/h；“今天晚上”和明确日期重复时按日期保留靠后的明确日期行。原始全页截图、逐日湿度截图、接口JSON、不可覆盖issue和模型字段继续留在运行证据目录；根层 `forecast_result.json` 仅作为旧链路兼容快捷文件保留。
- 人读文本：不再转录未来七天天气，也不再内嵌长提示词；三日最终发布区间和base→release变化统一显示为 `下限—上限`，不出现列表/元组括号。base与release比较明确标注“用于校核当天发布值，不作为模型准确率评价”；只有D+1完整实况核验用于评价准确性。修改建议按校核结果分为“需要大幅修改”“只更新数字”“无需修改”，不新增任意数值阈值。
- 当前归档整理：已将2026-08-11根层中明确属于预测的人读文件和预测清单移入 `预测发布材料`，旧 `今日简报AI输入.txt` 保存在 `预测发布材料/旧版输出/`，未删除；已为2026-08-12的17时基准预测建立发布材料目录，并放入预测汇总、固定提示词和用户确认的三日展开/七日概览同源图片。
- 是否改变业务规则/数据流/其他功能：未改变模型、lag/rolling特征、污染物预测值、区间、AQI反算、天气/湿度模型输入、evening/daily/verification口径或正式Word人工编辑边界；只改变人读材料的目录、表现形式和Weather.com发布截图组合。每日五图、周图、噪声和文字短报不受影响。
- 验证结果：Python编译通过，项目156项自动化测试全部通过；新增覆盖紧凑发布结果、区间格式、三级修改建议、固定提示词和卡片无缩放拼接。真实Weather.com页面连续实测确认目标日期去重后，三日图为8月12—14日、七日图为8月12—18日，最终图片均为公制℃/km/h且无“今天晚上”重复行。

## 2026-08-11 - 修复次日上午预测误用17时小时值门槛

- 问题现象：主菜单功能 `[2] 次日上午预测复核与发布数据生成` 在上午约7—8时已有当日小时实况时仍报“当日PM2.5有效城市小时值不足12个，不能形成17时临近值”，导致 `daily_release` 无法生成。
- 根本原因：`forecast_system.py::prepare_evening_pollution_context` 的上午路径复用了 `generate_daily_charts.py::parse_partial_hourly`，而该解析函数原本只服务前一日17时预测，固定要求截止小时不早于08时、PM2.5至少12个有效小时且O3必须形成完整连续8小时窗口；`daily_preview/daily_release` 因而错误继承了17时门槛。
- 实际修改文件/函数：修改 `generate_daily_charts.py::parse_partial_hourly`、`forecast_system.py::prepare_evening_pollution_context`、`forecast_system.py::run_daily_release`，并扩展 `test_daily_charts.py`。
- 修改内容：保留17时路径原有“至少12个PM2.5小时值、完整O3连续8小时窗口”规则；上午路径改为读取截至当前最新完整小时的真实观测，PM2.5至少要求最多3个有效小时，O3已满8小时则仍取连续8小时最大值，未满8小时则仅取01时起实际已有连续小时作为临时状态，并记录 `o3_proxy_window_hours`、`o3_proxy_is_full_8h` 和明确口径说明。该临时状态只进入现有lag/rolling模型重跑，不伪造小时数据，也不作为正式日实况写入训练历史。同步将daily固定模板文字校验提前到正式台账写入之前，避免失败批次留下孤立正式记录。
- 是否改变业务规则/数据流/其他功能：未改变预测模型、特征体系、AQI反算、预测区间或人工矫正规则；只是纠正上午动态更新入口错误复用17时准入条件。17时 `evening_base`、每日五图及其他下载/出图链路保持原行为。
- 验证结果：新增上午不足8小时和17时完整窗口回归测试；项目全部152项自动化测试通过，Python编译通过。使用失败批次真实文件 `每日简报归档/2026-08-11/当日正式预测/20260811_083640_972273/污染物输入/四国控站小时值_2026-08-11_01至08.xls` 验证得到PM2.5有效8小时、O3完整8小时窗口并成功通过解析。随后正式重跑在刷新平台数据前被“登录会话已失效”阻止，未写入任何 `daily_release` 或残缺正式台账；重新登录后可直接重跑功能 `[2]`。

## 2026-08-11 - 修复evening复合天气短语阻断并完成启动补建

- 问题现象：功能1已经完成污染物模型计算和天气识别，但天气字段“上午多云，下午晴朗”触发固定八段模板的内部标点校验，报“逐日预测模板字段中出现了额外逗号或句号”，未保存永久issue。
- 根本原因：`forecast_system.py::weather_cn` 没有把Weather.com新出现的分时复合天气短语压缩为不含内部逗号的简报字段；同时 `run_evening` 在执行 `forecast_sentence` 校验前已经写入预测验证和天气历史台账，导致失败批次留下孤立台账行。
- 实际修改：仅修改 `forecast_system.py` 和 `test_forecast_system.py`。将“上午多云，下午晴朗”规范为“多云转晴”；把三日固定模板文字生成/校验提前到正式台账写入之前；增加复合天气短语测试，继续确保整句固定7个中文逗号。失败批次的3条预测行和7条天气行在完整备份后从正式台账移除。
- 启动补建：复用本次08:15 Weather.com截图，正式生成 `evening_base_20260811T083214526515`；`nominal_issue_time=2026-08-10T17:00:00+08:00`、`actual_run_time=2026-08-11T08:32:14+08:00`、`backfilled=true`、`weather_snapshot_time=2026-08-11T08:15:55+08:00`。污染观测严格截止2026-08-10 17:00，完整日均截止2026-08-09，预测目标为8月11—13日；补建base默认排除正常17时回测。
- 业务与影响：未改变模型、污染特征、AQI反算、区间或业务口径；正式Word仍不自动生成。项目151项测试全部通过，永久issue、三条预测台账、截止时间和补建标记核验一致，失败批次不再残留于正式台账。

## 2026-08-11 - 修复文字短报区县站点类型异步切换

- 问题现象：一键每日全套的文字短报阶段提示“景德镇十五五国控站数量由预期的4变为8”，每日五图和噪声日报正常完成。
- 根本原因：`NewDistrictStationSelector` 点击“国控”后先更新 `StationTypeId=1` 和按钮状态，随后才异步重建地区树及站点列表；`generate_briefing.py::download_county_daily_data` 只固定等待1秒并检查隐藏字段，偶发在列表仍为“全部”8站时读取，未真正锁定国控4站。
- 实际修改：仅修改 `generate_briefing.py::download_county_daily_data`。每次切换国控/省控时先等待按钮激活、隐藏字段匹配且站点代码列表确实发生变化，再重新确认/勾选景德镇市，并等待对应列表明确收敛为4站；超时会报告实际站数，不忽略页面状态。
- 业务与影响：未改变区县口径，仍为十五五国控4站＋省控4站；未修改每日五图、噪声日报、统计公式、模板或归档结构。
- 验证结果：真实平台验证分别取得国控4站和省控4站并成功导出区县Excel；独立QA目录完整生成2026-08-10空气质量回顾及四区县排名；项目150项自动化测试全部通过。

## 2026-08-11 - 固定预测生命周期、同日上午动态更新与可追溯验证

- 本次问题/需求：把现有预测固定为 `D-1 evening_base -> D daily_release -> D+1 verification`；D日上午必须把D日最新小时污染状态和最新天气重新送入现有lag/rolling模型，不能再复制昨晚JSON。增加07时前可选 `daily_preview`，正式Word继续由用户人工编辑，预测模块只输出发布数据、核验和 `今日简报AI输入.txt`。
- 实际修改文件/函数：修改 `forecast_system.py` 的预测台账字段、`annotate_issue_predictions`、`save_immutable_issue`、`load_evening_base_issue`、`prepare_evening_pollution_context`、`predict_days`、`predict_days_from_daily_observations`、`run_evening`、`run_daily_release`、核验/比较/AI输入辅助函数及CLI；修改 `forecast_backtest.py` 的 `published_forecast_comparison`、`release_improvement_summaries`、摘要字段；修改 `briefing_launcher.py` 的 `daily`、`evening_forecast`、`main_menu`；扩展 `test_forecast_system.py`、`test_forecast_exports.py`、`test_forecast_backtest.py`。
- 修改内容：菜单 `[1]` 改为17时未来三日基准预测，`[2]` 改为次日上午预测复核与发布数据生成。每次issue在 `每日简报归档/<D>/预测版本/<issue_id>.json` 永久保存；快捷JSON只作兼容。原CSV台账向后兼容增加issue、来源、时效、观测截止、补建和分类核验字段。07时前运行保存可重复的 `daily_preview`，不覆盖也不替代唯一 `daily_release`，正式回测默认忽略preview和补建base。正式daily输出昨日核验、三日发布数据、昨晚差异、天气快照hash、数据截止及AI输入，不生成Word或短信；独立 `preview`/`sms` 入口仍保留。
- 修改原因：现有基础模型已经使用PM2.5/O3/AQI的lag/rolling近期状态；问题在于旧daily没有使用D日上午信息重跑，而不是缺少新矫正器。本次未新增人工加减规则、残差模型或重训练。
- 数据与验证：实况只补入实测、误差、命中和改善字段，历史预测点值/区间不回写；`daily_release` 通过 `source_issue_id` 与base逐目标配对。回测分别输出evening/release的MAE、Bias和覆盖率，并统计提高、降低、持平和平均绝对误差改善。
- 补建支持：`evening --backfilled --nominal-issue-time` 可记录名义发布时间、真实运行时间、天气快照时间及补建标记；补建base默认不进入正常17时回测或运行期残差样本。首次尝试因空气平台登录会话失效而停止且未写正式记录；会话恢复后于2026-08-11 08:32使用当日上午天气快照成功补建名义属于2026-08-10 17时、目标为8月11—13日的启动base，并明确标记为backfilled。
- 是否改变业务规则/数据流/其他功能：未改变模型、AQI反算、区间、污染审核/原始口径、周图、噪声或统计公式；预测工作流和归档数据流发生上述明确变化。每日/周报全套及独立文字短报不调用本预测daily，行为不变。
- 验证结果：Python编译通过；项目全部150项测试通过，其中新增覆盖当前小时状态进入lag1、模型重新调用、不可覆盖issue、base/release共存、source/cutoff、缺实况不伪造、补建标识、preview/补建base排除正式回测、改善统计。另在临时目录完成8月9日base、8月10日release、8月11日实况核验模拟，预测字段保持不变且base/release误差及改善标记正确。

## 2026-08-10/11 - 新增一键每日全套与一键周报全套顶层编排

- 修改日期：2026-08-10，2026-08-11按用户澄清将首项由完整简报纠正为文字短报。
- 本次问题/需求：在保留全部独立入口的前提下，新增一次输入汇报日期即可顺序执行日常成果的快捷入口；每日全套最终范围为文字短报、每日五图、噪声日报，不包含完整Word简报；周报全套在每日全套之后增加每周七图，并要求分项显示成功/失败、保留已生成归档、避免连续弹出多个资源管理器窗口。
- 实际修改文件/函数：修改 `briefing_launcher.py`，新增 `SuiteTaskResult`、`ask_suite_report_date`、`generate_short_report_for_date`、`generate_daily_charts_for_date`、`generate_noise_briefing_for_date`、`generate_weekly_charts_for_date`、`_execute_suite_task`、`run_full_suite`、`daily_full_suite`、`weekly_full_suite`，扩展 `run_python`、`generate_recap_and_sms` 和 `main_menu`；修改 `generate_daily_charts.py` 的 `parse_args/run`，新增可选 `--report-date`；修改 `noise_briefing/noise_menu.py` 的 `run_download_and_generate/parse_args/main`，新增非交互 `--download-and-generate`；修改 `output_directory.py` 的 `open_output_directory`，新增一键子进程弹窗抑制环境变量。测试同步修改 `test_briefing.py`、`test_daily_charts.py`、`test_noise_pipeline.py`、`test_output_directory.py`。
- 调用的现有正式入口：文字短报调用 `generate_briefing.py --date report_date-1` 获取昨日回顾/区县数据，再调用 `forecast_system.py sms --reference-date report_date` 生成短报；不调用 `forecast_system.py daily`，不检查前一日17时预测文件，也不生成完整Word简报。每日五图仍调用 `generate_daily_charts.py --manual-screenshot`；噪声日报调用噪声菜单原功能3的 `run_download_and_generate`；每周七图仍先调用 `generate_weekly_charts.py --download-only`，材料完整后用同一归档调用 `--existing-run-dir`。没有复制下载、计算、模板写入或PNG导出实现。
- 汇报日期传递：顶层只询问一次 `report_date`。文字短报所需回顾和每日五图统计日显式使用 `report_date-1`，短报归档、每日五图归档、噪声日报和每周七图均显式使用同一个 `report_date`；历史日期不再由这些一键调用分支回退到系统当天。单独运行各原入口时仍沿用原默认日期行为。
- 失败处理：文字短报、每日五图和噪声日报互相独立，某一项失败后仍继续尝试其余每日项，且不删除任何成功或失败归档；周报模式只有每日三项全部成功才执行每周七图，否则明确标记“未执行”。最终按项目逐项汇总返回码、原因和实际目录，不把部分成功笼统标为全部失败。
- 目录交互：一键子进程通过 `JINGDEZHEN_SUPPRESS_AUTO_OPEN=1` 暂停各自资源管理器弹窗，全部结束后由顶层最多打开一个“最后成功的图表结果目录”；打开失败仍不改变生成状态。单独运行每日、周图、噪声或日历时不设置该变量，原自动打开行为不变。
- 是否改变业务规则：否。未修改污染物或噪声统计口径、审核/原始切分、排名、公式、模板、图片内容或周区间定义。
- 是否改变业务数据流：底层业务数据流不变；仅新增顶层串行编排、统一日期参数和结果汇总。每日五图新增的 `--report-date` 只控制正式归档日期，`--date` 仍是数据统计日；噪声新增CLI只暴露原功能3。
- 是否影响其他功能：新增主菜单 `[13]`、`[14]`；原 `[1]` 至 `[12]`、噪声独立菜单、功能10两阶段、功能11离线重做、下载和调试入口全部保留。原独立入口的日期询问、归档结构和自动打开目录行为不变。
- 验证结果：Python编译通过；项目 `test_*.py` 全部通过。测试覆盖每日全套三项成功、周报全套四项成功且无中途输入、噪声失败时前两项结果保留且周图跳过、历史 `report_date` 同时进入回顾/SMS/每日五图/噪声/周图CLI、文字短报在没有预测设置和前一日17时预测文件时仍可执行、子任务弹窗被抑制而独立目录打开仍正常，以及原功能10、功能11、每日图和噪声链路既有回归。

## 2026-08-10 - 每周七图改用统一正式空气模板并修复三处模板保真问题

- 修改日期：2026-08-10。
- 本次问题/需求：每周七图应以用户实际维护的 `templates/空气质量模板-hbk.xlsx` 为唯一空气质量视觉真值源；修复区县累计标题动态年份破坏富文本、PM2.5周均值对比画面顺序相反，以及上周PM2.5浓度/排名标签被强制显示一位小数的问题，并核对用户新修订的距平图模板能否原样传递到最终XLSX和PNG。
- 根本原因：`generate_weekly_charts.py` 仍读取内容已经分叉的 `templates/周空气质量模板-hbk.xlsx`，所以用户修改统一正式模板不会影响周图；区县标题曾整串覆盖单元格富文本；横向条形图的源行顺序与画面自上而下方向相反，且模板特殊点格式原先绑定点序号；图3两条数据标签均为 `General + LinkedToSource`，但脚本把其源区域 `C7:O14` 强制设为 `0.0`，导致浓度和排名同时出现小数。
- 实际修改文件/位置：修改 `generate_weekly_charts.py` 的 `AIR_TEMPLATE`、`city_week_payload` 和样例排序；修改 `chart_runtime/update_weekly_excel_native.ps1` 的 `Write-CountyWeeklyTable`、`Write-CityWeeklyCharts`；修改 `test_weekly_charts.py`。用户另行修订了 `templates/空气质量模板-hbk.xlsx` 中的距平图，本次代码未硬编码或覆盖其颜色。同步更新本文件、`MODIFICATION_GUIDE.md`、`DATA_FLOW.md`、`FUNCTION_MODULES.md`、`CURRENT_STATUS.md`、`PROJECT_STRUCTURE.md`。
- 修改内容：功能10阶段2、功能11和指定归档离线生成统一复制 `templates/空气质量模板-hbk.xlsx`；区县标题只替换首4位动态年份字符，保留其余字符字体、粗体和PM2.5下标；图4源数据按浓度高到低写入，使横向条形图画面自上而下为低到高，并按城市名称搬移模板点格式；图3不再覆盖模板源单元格数字格式，继续由模板的链接格式显示整数。图1、3、5、6、7未重建Chart/series或修改布局，图6颜色完全继承当前模板的 `Series.Fill=#FF0000`、`InvertIfNegative=True`、`InvertColor=#70AD47`。
- 修改原因：消除每日/周图对两个已分叉空气模板的读取差异，使以后修改统一正式模板能够直接反映到周图，同时只修复已由模板基线证实的覆盖错误。
- 排序规则：未改变浓度或排名计算；只恢复正式横向图的展示契约——源数据高到低、最终画面自上而下低到高，同值继续按现有稳定城市名称顺序处理。
- 是否改变业务规则：否。污染物计算、周统计、排名值、距平值、审核/原始口径和区县/噪声字段均未变化。
- 是否改变数据流：仅周图空气模板输入由旧的独立副本改为每日/周图共用正式模板；平台下载、本地解析、payload、Excel保存后导出和归档结构均未变化。
- 是否影响其他功能：功能10阶段2、功能11及历史离线周图共同生效；每日五图原本已读取同一正式模板且代码未改，噪声、简报、预测和下载链路不受影响。旧 `templates/周空气质量模板-hbk.xlsx` 保留但不再是正式周图输入。
- 验证结果：Python编译通过，`test_weekly_charts.py`、`test_daily_charts.py`、`test_output_directory.py` 共45项通过。使用 `每周图表归档/2026-08-10/20260810_063640/原始数据` 完全离线同源生成到 `开发测试归档/weekly_template_fidelity_recheck_20260810_224852`，7张PNG和3个XLSX全部完成。图3最终浓度/排名均为整数，模板与最终XLSX数据标签均保持 `General + LinkedToSource`；图4画面自上而下为14.9至20.4，景德镇橙色、全省绿色随名称正确移动；图6最终XLSX和PNG均为正值红、负值绿。第3、4、6图ChartObject尺寸与当前正式模板一致，最终PNG均从保存后的同一最终XLSX导出。

## 2026-08-10 - 修复噪声日报出图完成后Excel COM收尾偶发卡住

- 修改日期：2026-08-10。
- 本次问题/需求：噪声日报功能3已经生成最终Excel和三张PNG，但控制台仍停在“正在读取同一文件夹的数据，更新 Excel 模板并导出三张高清图片……”，无法输出完成提示、自动打开结果目录或返回菜单；要求修复Excel COM收尾偶发阻塞，同时不得批量终止用户手工打开的Excel/WPS。
- 已确认根因：`update_noise_template.ps1` 在三张图片落盘后的 `Workbook.Close -> Excel.Quit -> COM释放 -> GC.WaitForPendingFinalizers` 收尾区间可能间歇性阻塞；`noise_generate.py` 原先使用无超时 `subprocess.run()`，`noise_menu.run_stream()` 又等待子进程stdout EOF，形成逐层无限等待。故障注入还确认，若异常子进程的后代继承stdout管道句柄，终止目标进程后继续调用无界 `communicate()` 也可能形成第二层EOF等待。
- 实际修改文件：修改 `noise_briefing/update_noise_template.ps1`、`noise_briefing/noise_generate.py`、`test_noise_pipeline.py`；同步更新本文件及 `MODIFICATION_GUIDE.md`、`FUNCTION_MODULES.md`、`CURRENT_STATUS.md`。检查了 `noise_briefing/noise_menu.py`，其父级流式读取无需再建立第二套超时；未修改该文件。
- 实际修改函数/位置：PowerShell新增 `Write-Phase`、`Get-LastRow`，调整 `Export-RangePicture`、`Export-NativeChart` 和主流程 `finally`；Python新增 `ExcelUpdateResult`、`run_excel_updater`、`validate_final_artifacts`、`_stop_owned_excel_and_powershell`、`_terminate_exact_excel_process`、进程身份/运行状态辅助函数，并修改 `main` 的Excel调用与最终产物判定；测试更新 `test_noise_daily_opens_output_after_three_final_images_are_checked`，新增 `test_noise_excel_process_has_bounded_safe_cleanup`。
- PowerShell COM收尾调整：启动Excel后通过 `Application.Hwnd` 取得本次实例PID，并把PID、PowerShell PID、随机令牌及阶段写入本次临时运行状态；明确记录Workbook保存、Close前后、Quit前后、COM释放前后、GC前后和准备退出。临时Range、Chart、ChartObject、Shapes、Worksheet等子对象显式释放后，再关闭并释放Workbook、退出并释放Excel Application；保留非阻断的优化GC，删除可能无限等待的 `GC.WaitForPendingFinalizers()`。
- Python超时及成功判定：Excel更新采用5分钟总上限；最终XLSX和三张可解析PNG均已落盘后，另给PowerShell 30秒COM收尾宽限。超时后先安全清理本次进程，再用openpyxl重新打开最终XLSX，并用Pillow验证三张文件确为尺寸有效的PNG；全部通过才按“出图成功、后台收尾异常”继续现有图片复核、完成提示和自动打开目录，任一产物缺失或损坏仍判失败。PowerShell输出改写入本次临时日志文件，结束后读取，不再依赖stdout管道EOF。
- 进程清理安全性：启动PowerShell前记录已存在的 `EXCEL.EXE` PID；运行状态必须同时匹配随机令牌和本次 `Popen.pid`，并再次确认目标映像名确为 `EXCEL.EXE`，才可按单个PID终止。任务启动前已经存在的Excel PID受保护；PowerShell只通过其 `Popen` 对象终止。没有使用 `taskkill /IM EXCEL.EXE /F`，不会清理WPS或其他Excel实例。
- 修改原因：把“正式产物生成成功”和“Excel后台正常退出”拆开判定，同时给正常计算/导出留足上限，并确保异常恢复仍可观测、可复核且不影响用户进程。
- 是否改变业务规则：否。未修改噪声统计公式、原始/审核拼接、声源识别、数据下载、模板、三张图内容或图片尺寸。
- 是否改变数据流：否。正常数据链仍为本地数据 -> payload -> Excel模板 -> XLSX/PNG -> 复核；仅增加运行状态、阶段日志、有界等待和COM异常恢复控制分支，归档目录结构不变。
- 是否影响其他功能：功能1只下载未改；功能2和功能3共用的本地生成链获得同一修复；空气质量、周图、噪声日历及用户手工Excel/WPS不受影响。
- 验证结果：PowerShell语法解析和Python编译通过，`test_noise_pipeline.py` 22项通过。使用真实归档 `噪声每日图表归档/2026-08-10/20260810_063624` 完全本地生成，18.7秒完成并记录全部收尾阶段，最终XLSX可打开，三张PNG分别为2861×910、1568×875、1839×402，无Excel残留，`noise_menu.generate_three_images` 收到EOF并返回0。故障注入在15.58秒内完成两分支：完整产物卡在 `Workbook.Close start` 时精确清理本次Excel/PowerShell并判成功；只生成Excel和图1时识别图2、图3缺失并判失败。另用上层 `noise_generate.main` 注入 `Excel.Quit start` 卡住，确认输出安全清理提示、完成提示、`OUTPUT_DIR`，自动打开回调调用一次且返回0；预先存在的伪用户Excel全过程保持运行，所有测试辅助进程最终均已退出。

## 2026-08-10 - 噪声日历正式改为可编辑Excel并完成8月大字4:3版

- 修改日期：2026-08-10。
- 本次问题/需求：以现有二维交叉表为基础正式生成“2026年8月景德镇市噪声日历图”Excel；客观指标直接使用噪声日报归档中的混合口径站点日报，主要噪声源保留人工判断入口，人工填写后由Excel自动更新日格并汇总周/月噪声源；周统计必须计算，底部年累计达标率必须与噪声2图一致；最终结果以可编辑Excel为主，不再生成正式PNG；版式改为大标题、大字体、约4:3的横向宽版，并保留7月回归页。
- 根本原因：原独立样图链仍分别读取审核段和最近原始段、只输出日/周统计，没有月统计和年累计区域；主要噪声源只能为空，正式目录还输出两张PNG。原版列宽与行高形成偏纵长画面，字体在完整日历中偏小。首次人工回填联动验证还发现，Excel用`INDEX`读取空白声源时可能得到数值0，导致周汇总尾部出现“、0”。
- 实际修改文件：修改 `chart_runtime/noise_calendar_builder/build_july_august_cross_table.mjs`、`templates/噪声日历二维交叉表模板_2026年7月和8月测试.xlsx`、`test_noise_pipeline.py`；新增模板备份 `templates/备份模板/噪声日历二维交叉表模板_2026年7月和8月测试_正式化前_20260809.xlsx`；同步更新本文件及 `AI_CONTEXT.md`、`MODIFICATION_GUIDE.md`、`BUSINESS_RULES.md`、`DATA_FLOW.md`、`FUNCTION_MODULES.md`、`CURRENT_STATUS.md`、`PROJECT_STRUCTURE.md`。
- 实际修改函数/位置：新增/调整 `loadAnnualRateFromNoise2Payload`、`labelMixedSourceRows`、`buildMonthSummary`、`joinedUniqueTextExpression`、`buildCalendarLayout`、`fillCalendarFormulas`、`fillMonthlyAndAnnualSummary`、`fillDailySheet`、`buildPolicyTemplate`、`assertSavedCalendarValues` 和 `main`；`findLatestSourceArchive` 改为寻找同次混合口径站点日报与噪声2图载荷。
- 修改内容：站点日数据只读 `站点日报_混合口径_本年截至昨日_*.xlsx`；`日统计明细`黄色G列成为唯一人工声源入口，日历每日格自动引用，周/月按首次出现顺序自动去重汇总；空白源显式转换为空文本。8月1日至8日客观数据自动填入，未来日期不伪造；右侧周统计继续输出日达标率平均、超标站点合计、有效站点平均；底部新增月统计、月主要噪声源和年累计达标率，年累计直接读取同次 `噪声每日图表数据.json` 中噪声2图的景德镇市 `night_rate`。正式结果改为 `2026年8月景德镇市噪声日历图.xlsx` 加统计JSON，PNG只作为 `开发测试归档` 内部QA预览。8月页置于工作簿首位，7月页保留用于历史回归。
- 修改原因：把人工才能判断的声源与可自动计算的客观指标分开，同时使人工填报后无需再次运行程序即可在同一个Excel中完成日、周、月汇总；正式交付保留可编辑性并按用户给定方向提高可读性。
- 是否改变业务规则：没有改变噪声日报、噪声周图、平台状态优先、无效站点分母或Ln限值等既有规则；新增/明确的仅是独立噪声日历Excel的展示与填报规则，以及月统计和年累计展示来源。
- 是否改变数据流：是，仅改变独立噪声日历链路：从“审核段+最近原始段 -> Excel+正式PNG”改为“同次混合口径日报+噪声2图载荷 -> 可编辑Excel+统计JSON -> 人工填黄色G列 -> Excel公式自动更新日/周/月声源”。该链路仍不访问平台，也未接入噪声菜单。
- 是否影响其他功能：只影响独立噪声日历模板和生成脚本；噪声日报三图、噪声周图、空气质量图表、下载流程和噪声2图计算均未修改。
- 验证结果：Node语法检查通过，`test_noise_pipeline.py` 21项通过。使用 `噪声每日图表归档/2026-08-09/20260809_075223` 的真实混合口径文件生成 `噪声日历图归档/2026-08-09/20260810_000031/2026年8月景德镇市噪声日历图.xlsx`；8月完整页QA尺寸1809×1360，宽高比1.330（接近4:3），标题46磅，表头22磅，日格19至20磅。Excel COM关闭重开验证：手填8月1日“交通噪声”、2日“施工噪声”、3日“交通噪声”后，三个日格、两段周汇总和月去重汇总全部联动正确，空源0计数为0；月平均显示81.3%，年累计84.2%与噪声2图载荷一致。最终正式目录只含XLSX和JSON；7月回归页、未来日期空白规则、导出后公式错误扫描和既有噪声测试均通过。

## 2026-08-09 - 替换正式周图日历模板、改用O3 P90并恢复模板标题字重

- 修改日期：2026-08-09。
- 本次问题/需求：将“备份模板”中的 `周图日历模板-2026年8月至12月-空白版.xlsx` 作为功能10、功能11和历史离线生成共用的新正式周日历模板；日历中PM2.5继续显示目标月算术平均值，O3“平均值”必须按目标月日值的P90计算。首次验证还确认生成图标题比源模板偏细，需要恢复源模板的加粗和中西文字体组合。
- 根本原因：正式入口一直固定读取 `templates/周图日历模板-hbk.xlsx`，原文件只含旧的8月正式页；指定空白版已经包含8月至12月页，且其标题、日期网格和各月动态汇总位置与 `Get-CalendarLayout/Write-CalendarPanel` 的现有计算契约一致。代码原先对PM2.5和O3都使用 `$sum / $count`，没有O3 P90分支；`Set-CalendarTitleCell` 还把源模板16磅加粗标题强制改为不加粗，并把模板中Times New Roman的 `PM2.5/O3` 字符覆盖为中文字体。
- 实际修改文件：替换 `templates/周图日历模板-hbk.xlsx` 的文件内容；新增旧正式模板备份 `templates/备份模板/周图日历模板-hbk_替换前_20260809.xlsx`；保留且未修改指定来源 `templates/备份模板/周图日历模板-2026年8月至12月-空白版.xlsx`；修改 `chart_runtime/update_weekly_excel_native.ps1`、`test_weekly_charts.py`；同步更新 `docs/ai_context/CHANGELOG.md`、`AI_CONTEXT.md`、`MODIFICATION_GUIDE.md`、`BUSINESS_RULES.md`、`DATA_FLOW.md`、`FUNCTION_MODULES.md`、`CURRENT_STATUS.md`。正式运行路径和文件名保持 `templates/周图日历模板-hbk.xlsx`，未修改 `generate_weekly_charts.py`。
- 实际修改函数/位置：新增 `Get-PercentileInc`；修改 `Write-CalendarPanel`，只收集目标月份有效值，PM2.5沿用算术平均，O3改用与Excel `PERCENTILE.INC(values, 0.9)` 一致的线性插值P90，仍显示“平均值”标签并保留1位小数；修改 `Set-CalendarTitleCell`，恢复模板的方正小标宋简体16磅加粗，并对 `PM2.5/O3` 字符恢复Times New Roman加粗和数字下标。没有修改 `Get-CalendarLayout`、日历写入地址或 `Write-CalendarWorkbook` 的动态截图范围。
- 修改原因：让第1张周日历图直接使用用户指定的8月至12月正式视觉模板，并按补充口径正确汇总O3；标题格式按源模板实测属性恢复，避免程序写入动态年份时破坏模板风格。
- 是否改变业务规则：是，仅将周日历O3目标月汇总从算术平均改为P90；PM2.5、日期范围、审核/原始切换、跨月展示、颜色阈值、周统计和第2至第7张图规则不变。
- 是否改变数据流：否。功能10阶段2和功能11仍通过同一个 `MASTER_TEMPLATE`、同一个 `--existing-run-dir` 本地生成链路复制正式模板、写入和截图；没有增加平台访问，也没有改变归档目录或输出文件名。
- 是否影响其他功能：只影响每周七图第1张日历图的正式模板内容、O3汇总数值和标题保真。功能10、功能11及指定日期/历史离线生成自动共同生效；第2至第7张周图以及每日图、噪声日报、简报和预测不受影响。
- 验证结果：模板SHA-256确认新正式文件与指定空白版完全一致，指定来源哈希保持不变，替换前备份与旧正式文件哈希一致。PowerShell语法检查通过，`test_weekly_charts.py` 21项通过。使用2026-08-09真实归档材料经 `--existing-run-dir` 完全离线生成3个工作簿和7张PNG：8月1日至2日正常填值、8月3日以后数值为空；O3上年完整月P90为104.0、本年截至8月2日P90为82.6，均与台账独立重算一致；生成后四个标题均为16磅加粗，污染物字符为Times New Roman且下标正确。8月至12月工作表的四组标题及动态汇总格逐月匹配；第2至第7张PNG与标题修复前同源结果逐文件SHA-256一致。

## 2026-08-09 - 统一原生ChartObject导出能力并保留周图负值反转色

- 修改日期：2026-08-09。
- 本次问题：周图第6张 `PM2.5浓度距平图` 的最终XLSX保留了模板正负值双色规则，但自动PNG把负值柱渲染成白色；同时需要查清每日与周图是否重复维护了不同的原生Excel图表导出逻辑，不能通过按数值硬编码红绿来掩盖渲染问题。
- 每日/周图原出图方式差异：每日正式五图全部调用 `Export-RangePicture`，分别复制 `D37:O52`、`D101:O116`、`B3:AH33`、两份 `O1:AD27`，实际链路均为 `Range.CopyPicture(xlPicture) -> 临时Chart -> Chart.Export -> Python裁剪`；每日脚本原有 `Export-NativeChart` 和 `Export-VisibleRangeScreenshot` 均未被正式流程调用。周图第1、2、5、7张调用 `Export-RangePng`，同样是 `Range.CopyPicture -> 临时Chart -> Chart.Export`；第3、4、6张原来调用独立的 `Export-ChartPng`，直接对正式ChartObject执行 Microsoft Excel `Chart.Export`。每日未调用的 `Export-NativeChart` 与周图 `Export-ChartPng` 实质相同，属于不必要的历史重复；每日正式区域图与周图原生ChartObject用途不同，保留各自链路是必要差异。
- 根本原因：正式模板的距平系列填充为 `#70AD47`，`InvertIfNegative=True`，负值反转色为 `#FF0000`；底层图表XML存在 `c14:invertSolidFillFmt`。Microsoft Excel COM能够读到 `InvertColor=255`，但无论使用直接 `Chart.Export`、每日的 `Range.CopyPicture -> 临时Chart`、`ChartObject.CopyPicture` 还是Excel窗口像素直截，都把负值反转填充渲染为白色。WPS/KET对同一个最终XLSX直接 `Chart.Export` 会正确按XML渲染红色负柱和绿色正柱。因此根因是渲染器对模板负值反转色的兼容差异，不是模板、数据、保存顺序或颜色规则丢失。
- 实际修改文件：新增 `chart_runtime/native_chart_export.ps1`；修改 `chart_runtime/update_excel_native.ps1`、`chart_runtime/update_weekly_excel_native.ps1`、`test_weekly_charts.py`；同步更新 `docs/ai_context/CHANGELOG.md`、`AI_CONTEXT.md`、`MODIFICATION_GUIDE.md`、`DATA_FLOW.md`、`FUNCTION_MODULES.md`、`CURRENT_STATUS.md`、`PROJECT_STRUCTURE.md`。未修改模板、Python业务计算或 `BUSINESS_RULES.md`。
- 实际修改函数/位置：共享脚本新增 `Export-NativeChartObjectPng`、`Export-NativeChartsFromFinalWorkbook`；每日运行时加载共享脚本并删除未被调用的重复 `Export-NativeChart`；周运行时删除 `Export-ChartPng`，将 `Export-AirWeeklyCharts` 拆为 `Export-AirWeeklyRangePictures` 和 `Export-AirWeeklyNativeCharts`，并在 `Write-DistanceChartDiagnostics` 中补记 `InvertColor`。回归测试 `test_native_weekly_charts_export_at_template_object_size` 增加共享加载、KET渲染、最终工作簿导出顺序和禁止改ChartObject尺寸的约束。
- 最终采用方式：空气质量周模板仍先由Microsoft Excel写入、计算、保存并关闭；第2、5张继续从重新打开的最终工作簿按原区域截图；第3、4、6张通过共享能力由WPS/KET重新打开同一最终XLSX，只读取正式ChartObject并按原生对象尺寸直接导出。共享导出不修改数据、series、Point、颜色、Left/Top/Width/Height，不经过剪贴板、临时Chart或后处理裁剪；KET即使返回False，也以实际PNG存在且大于1000字节为成功依据。若无法启动KET则明确失败，不再静默输出颜色错误的PNG。
- 验证方法：对同一个最终XLSX分别执行周图旧 `Chart.Export`、每日未调用的 `Export-NativeChart` 等价路径、每日正式 `Range.CopyPicture` 路径、`ChartObject.CopyPicture`、Excel窗口直截和WPS/KET `Chart.Export`；再用原问题归档 `20260809_192305` 的同一组原始材料完全离线生成到 `每周图表归档/2026-08-09/20260809_同源渲染统一验证_220642`，核对最终XLSX属性、PNG像素、七图完整性和日志。
- 验证结果：Microsoft Excel的两种直接Chart导出PNG完全同哈希且负柱均为白色，每日正式Range复制及可见路径也为白色；WPS/KET无需改色即可恢复模板双色。正式模板与最终XLSX均为 series正值色 `#70AD47`、`InvertIfNegative=True`、负值反转色 `#FF0000`，series公式保持 `B20:B23/C20:C23`。最终PNG四点实测为 `-1.5 -> #FF0000`、`0.2 -> #70AD47`、`2.2 -> #70AD47`、`-0.8 -> #FF0000`；第3、4图标题、坐标轴、数据标签、系列颜色和内容完整，第6图为原生 `723×567`，七张PNG和三个工作簿均成功生成。三个PowerShell脚本语法通过，`test_weekly_charts.py` 与 `test_daily_charts.py` 共35项测试通过。
- 是否改变业务规则：否。未改变周统计公式、距平计算、排名、数据源、模板颜色定义或业务口径。
- 是否改变数据流：只改变第3、4、6张PNG最后一步的原生渲染器和共享代码入口，即“最终XLSX -> WPS/KET读取正式ChartObject -> PNG”；数据准备、解析、计算、payload、模板写入、保存和第1、2、5、7张链路不变。
- 是否影响其他功能：每日五图正式出图行为不变，只移除未调用的重复函数并加载共享能力；第1、2、5、7张周图、功能10/11、下载复用、噪声和其他图表不变。周图第3、4、6张现在要求本机WPS/KET可用，这是为避免生成已知颜色错误PNG的显式运行条件。

## 2026-08-09 - 每周PNG改为从保存后重开的最终工作簿导出

- 问题现象：同一次归档 `每周图表归档/2026-08-09/20260809_192305` 中，手工打开 `空气质量每周图表模板_2026-08-09.xlsx` 时距平图样式正确，但同目录自动生成的 `6_PM2.5浓度距平图.png` 与工作簿中所见不一致。原PNG为 `2015×1561`，而关闭并重新打开同一最终XLSX、不修改任何数据和样式后直接导出的图为 `507×397`，且视觉恢复为工作簿中的紧凑布局。
- 根本原因：旧执行顺序是“写数据 -> 临时放大正式ChartObject -> 导出PNG -> 恢复ChartObject -> 保存XLSX”。因此PNG记录的是保存前的瞬时放大状态，归档XLSX记录的却是随后恢复尺寸后的正确状态；这解释了为什么用户打开归档Excel正确、同目录PNG错误。距平图PNG直接来自正式空气质量工作簿的 `国控站点距平结果` 工作表、名称为 `Chart` 的第1个ChartObject，不存在距平图专用临时Workbook或临时Chart；第2、5张单元格区域图仍会按既有逻辑使用临时Chart承载 `Range.CopyPicture`，与本问题无关。
- 实际修改文件/函数：修改 `chart_runtime/update_weekly_excel_native.ps1` 的主执行段、`Write-CityWeeklyCharts`、`Write-StationWeeklyCharts`、`Write-CountyWeeklyTable`、`Export-AirWeeklyCharts`、`Export-ChartPng`，新增环境变量控制的 `Write-DistanceChartDiagnostics` 及颜色读取辅助函数；修改 `test_weekly_charts.py:test_native_weekly_charts_export_at_template_object_size`。同步更新 `docs/ai_context/CHANGELOG.md`、`MODIFICATION_GUIDE.md`、`DATA_FLOW.md`、`FUNCTION_MODULES.md`、`CURRENT_STATUS.md`。
- 修改内容：空气质量模板的数据、公式和必要动态文字全部写完后先 `Save` 并关闭工作簿，再以只读方式重新打开本次归档中的最终XLSX，最后从该工作簿导出第2至第6张PNG。第3、4、6张直接导出重新打开后的正式ChartObject；不再在写表函数中抢先截图，也不再修改ChartObject的 Left/Top/Width/Height。设置 `JZH_WEEKLY_CHART_DIAGNOSTICS=1` 时记录保存前、保存后、关闭重开后三阶段的 Workbook、Worksheet、ChartObject边界、series与逐点RGB，默认运行不产生诊断文件。
- 同一次运行诊断：使用原问题归档 `20260809_192305` 的原始材料离线生成验证归档 `20260809_同源修复验证_213952`。A（保存前）、B（保存后）、C（关闭重开最终XLSX）三阶段的 ChartObject 均为 `Left=386.4072, Top=243.0643, Width=541.4929, Height=423.9000`；series填充为 `4697456/0x47AD70`，负值点填充为白色 `16777215/0xFFFFFF`、黑色边线 `0/0x000000`，正值点填充为 `0x47AD70`、白色边线，`InvertIfNegative=True`，四点数值始终为 `-1.535714、0.178571、2.178571、-0.821429`。说明保存过程没有改变数据或Point格式，旧差异发生在保存前的瞬时截图状态。
- 关键实验与验证：修复流程生成的第6图为 `507×397`、8548字节；关闭Excel后重新打开同一验证归档的最终XLSX、不再修改任何内容并再次直接导出，所得PNG同为8548字节，SHA-256与正常流程PNG完全相同。更关键的是，直接重开原问题归档 `20260809_192305` 的最终XLSX所得PNG也具有同一个 SHA-256 `F1F782380CCBADDFCF99A376B5325C8AB668D3318AE7B162F047221DF76D8240`，而原错误PNG为27704字节且哈希不同，证明修复后的PNG与原问题XLSX中正确图表完全一致。PowerShell语法解析通过，`test_weekly_charts.py` 与 `test_daily_charts.py` 共35项测试通过。没有修改模板、周统计、距平计算、排名、颜色规则、series公式或PNG后处理。
- 是否影响其他功能：只改变空气质量周图第2至第6张PNG相对于最终工作簿的导出时机；第1张日历图和第7张噪声图链路不变，每日图、下载/复用、功能10阶段边界、功能11离线性质及其他业务功能不受影响。

## 2026-08-09 - 恢复每周原生图表的正式模板视觉比例

- 问题现象：每周七图中的原生Excel图表与正式模板观感明显不一致，尤其 `6_PM2.5浓度距平图.png` 存在画布和空白过大、标题/坐标轴/标签相对偏小、正负柱布局松散的问题；`3_上周PM2.5浓度及省排名情况.png`、`4_PM2.5周均值对比.png` 也有相同的比例失真。
- 根本原因：`update_weekly_excel_native.ps1:Export-ChartPng` 在导出前把模板 `ChartObject.Width/Height` 临时放大 3.5～4 倍，再调用Excel `Chart.Export`。Excel改变图表对象尺寸时不会同步等比例放大标题、坐标轴字体和PlotArea内部布局，因此得到“大画布、小图内元素”的PNG；导出后即使恢复对象尺寸，也无法修复已经导出的图片。每日图中的 `Export-NativeChart` 则直接按模板原生对象尺寸导出，没有这个问题。
- 模板/生成工作簿核查：正式模板与修复前、修复后的生成工作簿均保留原图表对象。三个对象的数量、名称、ChartType、Left/Top/Width/Height、GapWidth、坐标轴字号和series公式一致；脚本没有删除或重建图表，没有 `NewSeries`，没有重设series公式、PlotArea、字体、颜色、图例或坐标轴样式。距平图左侧 `B19:C23` 是原图的辅助数据源，series继续引用 `B20:B23/C20:C23`；最终第6图按正式流程只导出图表对象，不把辅助数据表重新拼入PNG。
- 实际修改文件/函数：修改 `chart_runtime/update_weekly_excel_native.ps1` 的 `Export-ChartPng` 及 `Write-CityWeeklyCharts`、`Write-StationWeeklyCharts` 调用；修改 `test_weekly_charts.py`，新增模板原生尺寸导出的回归约束；同步更新 `docs/ai_context/CHANGELOG.md`、`MODIFICATION_GUIDE.md`、`DATA_FLOW.md`、`FUNCTION_MODULES.md`、`CURRENT_STATUS.md`。
- 修改内容：删除 `Export-ChartPng` 的 `Scale` 参数以及对 `ChartObject.Left/Top/Width/Height` 的临时读取、放大和恢复；三个原生图表现在与每日原生图表相同，直接对复制后模板中的既有 `ChartObject.Chart` 调用Excel `Export`。没有修改用于日历、区县表、四站表、噪声表的 `Export-RangePng`，也没有修改模板或PNG后处理。
- 受影响周图：只修复第3、4、6张原生图表。第1张日历图、第2张区县表、第5张四站浓度及距平表、第7张噪声表是模板单元格区域截图，不经过 `Export-ChartPng`，本次保持原逻辑和尺寸不变。
- 验证结果：PowerShell语法检查通过，`test_weekly_charts.py` 与 `test_daily_charts.py` 共35项测试通过。使用完整既有材料通过 `--existing-run-dir` 完全离线重生成到 `每周图表归档/2026-08-09/20260809_204502`，7张PNG及3个工作簿均成功生成。第3图由 `2006×1147` 恢复为模板原生 `574×329`，第4图由 `2144×1057` 恢复为 `613×302`，距平图由 `2015×1561` 恢复为 `507×397`；其余4图尺寸逐像素不变。生成工作簿中三个图表对象的尺寸、类型、GapWidth、坐标轴字号和series公式与正式模板一致。距平数据仍为 `-1.535714、0.178571、2.178571、-0.821429`，PNG显示修约值 `-1.5、0.2、2.2、-0.8`，数据、排序和正负值未改变。
- 是否影响业务规则：否。未修改周统计公式、数据源、payload、排名、距平计算、区县/噪声口径、模板内容或归档结构；只修复原生图表导出尺寸导致的视觉失真。

## 2026-08-09 - 图表生成成功后统一打开本次结果目录

- 修改日期：2026-08-09。
- 本次需求：每日五图、每周七图、噪声日报和独立噪声 7 月/8 月日历样图成功生成最终图表后，自动打开本次实际归档目录；只下载、只准备材料、诊断和失败分支不得打开，资源管理器启动失败也不得把出图任务改判为失败。
- 实际修改文件：新增 `output_directory.py`、`test_output_directory.py`；修改 `briefing_launcher.py`、`generate_daily_charts.py`、`generate_weekly_charts.py`、`noise_briefing/noise_menu.py`、`noise_briefing/noise_generate.py`、`chart_runtime/noise_calendar_builder/build_july_august_cross_table.mjs`、`test_daily_charts.py`、`test_weekly_charts.py`、`test_noise_pipeline.py`；同步更新 `docs/ai_context/CHANGELOG.md`、`AI_CONTEXT.md`、`MODIFICATION_GUIDE.md`、`FUNCTION_MODULES.md`、`CURRENT_STATUS.md`。
- 实际修改函数/类：新增 `output_directory.open_output_directory` 和 CLI `main`；修改 `briefing_launcher.daily_charts`、`weekly_charts`、`weekly_charts_from_existing` 的完成提示，修改 `generate_daily_charts.main`、`generate_weekly_charts.main`、`noise_briefing.noise_generate.main`、`noise_briefing.noise_menu.generate_three_images`、`run_download_only`、噪声日历脚本 `main`；新增噪声日历脚本内部桥接函数 `openOutputDirectory`。
- 修改内容：共享函数优先使用 Windows `os.startfile` 打开已确认存在的目录，并提供 `explorer.exe` 后备；失败时只输出“图表已生成，但自动打开目录失败，请手动打开：xxx”并返回 `False`，CLI 始终保持成功退出。每日图只在非 `--download-only` 的 `run` 成功后打开 `run_dir`；周图只在 `generate_weekly_outputs` 成功后打开，功能 10 阶段 1 和仅保存分支不打开，功能 10 阶段 2 及功能 11 共用的 `--existing-run-dir` 成功分支会打开；噪声日报在三张 PNG 校验且输入归档复制完成后打开 `output_dir`，并删除噪声仅下载菜单原有的自动打开；独立日历样图在工作簿、两张 PNG、JSON 和导出后复核全部完成后，通过共享 CLI 打开 `outputDir`。
- 修改原因：统一图表输出类功能的完成反馈，同时严格区分“材料已准备”和“最终图表已生成”，避免用户在总归档根目录中再次查找本次结果，也避免打开资源管理器失败触发重复下载或重复出图。
- 是否改变业务规则：否。未修改统计口径、公式、排名、模板、PNG 内容、数据复用或归档结构。
- 是否改变数据流：否。平台下载、本地解析、计算、payload、Excel 和 PNG 流程不变；只在最终成功状态之后增加非阻断的 Windows 目录打开交互。
- 是否影响其他功能：只影响四条图表成功链路的完成后交互。简报、预测、下载中心、登录和纯材料准备不调用该能力；功能 11 的完全离线性质保持不变。
- 验证结果：Python 静态编译通过，噪声日历 MJS 通过 Node `--check`；`test_output_directory.py`、`test_daily_charts.py`、`test_weekly_charts.py`、`test_noise_pipeline.py` 共 56 项测试通过。测试覆盖每日成功打开及 `--download-only` 不打开、周图 `--existing-run-dir` 成功打开及准备成功/失败不打开、功能 10 仅保存不进入生成、共享打开器失败时仍返回成功并给出手工路径，以及噪声日报/日历调用点均位于最终图片和导出复核之后。

## 2026-08-09 - 修复PM2.5全省排名图左侧孤立“2026”

- 问题现象：自动生成的 `PM2.5全省排名_2026-08-09.png` 在图表白色区域左侧、最终PNG范围内出现孤立“2026”，O3排名图没有同类问题。
- 根本原因：原模板 `PM2.5全省排名` 工作表的可见标题实际位于合并单元格 `O2:AB2`，`O2` 公式为 `=TEXT(B16,"YYYY年m月d日")&C16`，原始 `O4` 为空。`update_excel_native.ps1:Write-RankingResult` 错把PM2.5和O3共用为 `O4` 标题，额外向PM2.5的 `O4` 写入“2026年8月8日全省PM2.5排名”。PM2.5图表对象左边界比O列左边界右移约27.35磅，图表覆盖了O4大部分文字，却留下左侧前缀“2026”；`Export-RangePicture` 又导出 `O1:AD27`，后续 `_crop_ranking_content` 会把任何非白内容计入边界，因此该前缀进入最终PNG。这是程序错误写入，模板、截图地址和裁剪范围本身没有发生偏移。
- 实际修改文件/函数：修改 `chart_runtime/update_excel_native.ps1` 的 `Write-RankingResult`，更新 `test_daily_charts.py:test_native_ranking_labels_are_large_compact_single_columns`；同步更新 `docs/ai_context/CHANGELOG.md`、`MODIFICATION_GUIDE.md`、`FUNCTION_MODULES.md`。
- 修改内容：只有O3继续把可见标题写入其真实合并区域 `O4:AB4`；PM2.5保留模板 `O2:AB2` 标题公式，并确保错误重复标题单元格 `O4` 为空。没有改动 `Export-RangePicture` 的 `O1:AD27` 地址，也没有改动 `crop_ranking_pngs`/`crop_rendered_pngs`、图表对象尺寸或后处理图片。
- 验证结果：PowerShell语法解析通过，`test_daily_charts.py` 15项测试通过。使用原归档 `20260809_074853/出图数据.json` 重新生成 `20260809_191236`：新工作簿 `O2` 公式保留、`O4` 为空，排名仍为 `1,2,3,4,4,6,6,6,9,10,11`，PM2.5值仍为 `11,13,14,15,15,16,16,16,17,18,21`。裁剪前和最终PM2.5 PNG均无孤立“2026”，标题、Y轴、城市名、底部排名/数值表和右侧图例完整；PM2.5最终图高度保持1127像素，仅因去掉左侧错误内容而收窄94像素。O3、年累计、月累计、小时热力图的最终尺寸与修复前一致。
- 是否影响其他功能：不影响排名数值、排序、颜色分级、标题语义、坐标轴、图例、Excel模板或其他每日图截图范围。生成工作簿中排名源数据和PM2.5标题公式均保留。

## 2026-08-09 - 功能10拆分为数据准备和本地生成两阶段

- 修改日期：2026-08-09。
- 本次需求：菜单功能 10 仍叫“一键生成每周七图”，但必须先完成并检查城市、上年同期、四国控站、区县累计同比和两段噪声材料，再由用户选择立即本地生成或仅保存；下载失败时保留成功文件，下次只补缺失项。功能 11 继续作为完全离线的历史重做/人工补数入口。
- 实际修改文件：`briefing_launcher.py`、`generate_weekly_charts.py`、`test_weekly_charts.py`、`docs/ai_context/CHANGELOG.md`、`AI_CONTEXT.md`、`MODIFICATION_GUIDE.md`、`DATA_FLOW.md`、`FUNCTION_MODULES.md`、`CURRENT_STATUS.md`。
- 实际修改函数/类：修改 `briefing_launcher.weekly_charts`、`generate_weekly_charts.main`；新增 `briefing_launcher.latest_prepared_weekly_run`、`generate_weekly_charts.weekly_preparation_status`、`write_weekly_preparation_status`、`generate_weekly_outputs`；扩展 `WeeklyChartTests` 的阶段流程、失败保留、材料状态、仅保存和离线生成测试。
- 修改内容：功能 10 阶段 1 固定调用 `--download-only`，继续使用 `download_payload` 和 `_reuse_previous_file` 复用当天有效材料；完成后逐项输出 `[√]/[×]` 并写入 `每周七图数据准备情况.txt`。下载失败写 `数据准备失败.txt`，保留成功文件，不创建“生成失败”标记也不运行模板更新。材料齐全后菜单显示“生成/仅保存/返回”；选择生成时固定以当前归档调用 `--existing-run-dir`，只做本地解析、计算、payload、Excel 和 PNG。`generate_weekly_outputs` 单独封装模板更新/截图阶段。保留旧 `仅下载完成.txt` 标记以兼容既有检查，同时新增 `数据准备完成.txt` 作为菜单阶段边界。
- 修改原因：外部平台下载不稳定，不应让某一项失败导致成功材料失去价值，也不应在用户尚未确认时自动进入耗时的 Excel/PNG 生成；现有下载复用和离线恢复能力已经足以支持两阶段编排，无需重写周图系统。
- 是否改变业务规则：否。未修改完整周定义、周统计公式、城市/站点口径、区县累计字段、噪声统计规则、模板或七图内容。
- 是否改变数据流：是。菜单功能 10 从“下载后立即生成”改为“在线准备/复用并检查 -> 用户确认 -> `--existing-run-dir` 完全离线生成”；功能 11 的离线数据流保持不变。
- 是否影响其他功能：不影响每日图、简报、预测、噪声日报或模板运行时。功能 11 保持独立入口和完全离线行为；直接执行原 CLI 仍兼容原参数。
- 验证结果：Python 编译通过；`test_weekly_charts.py` 与 `test_daily_charts.py` 共 31 项测试通过，覆盖缺少区县材料的 `[×]` 状态、准备失败保留文件且不调用生成器、菜单准备后离线生成、仅保存数据、`existing_only=True` 离线入口。真实平台首次准备形成 `20260809_185307` 完整归档；再次准备 `20260809_185706` 在 0.8 秒内复用城市日均、`national_stations.json`、上年同期、四国控站、区县累计同比及噪声审核/原始段，没有重新进入相应下载页面。随后以 `--existing-run-dir` 对该归档离线生成，42.5 秒完成 3 个 Excel 和 7 张 PNG，无失败标记。

## 2026-08-09 - 修复每周七图区县累计同比报表下载

- 修改日期：2026-08-09。
- 报错现象：菜单功能 10 的前 3 项下载正常，第 4 项“区县浓度及同比变化情况表(PM2.5保留一位小数)”连续两次报“已找到区县同比报表标签，但点击后没有切换到含本期和同期日期的页面”。
- 根本原因：目标入口仍是 `span.tab-item[key="DistrictPollutantAnChange_Copy_1"]`，目标子页仍为 `/Page/DistrictPollutantAnChange_Copy_1`，本期/同期日期控件也没有改名。平台会先显示页签文字，再异步初始化默认报表和懒加载 iframe；旧代码点击后仅等待 800 ms，并在 4 秒内未发现表单时再次点击同一页签。慢加载时第二次点击会重置目标 iframe，导致一直停在 `about:blank`、默认报表或空白子页。平台首页壳还可能暂时返回 502，而目标报表直达子页仍可访问，这与登录失效不是同一问题。
- 修改文件：`generate_daily_charts.py`、`generate_weekly_charts.py`、`test_daily_charts.py`、`docs/ai_context/CHANGELOG.md`、`DATA_FLOW.md`、`FUNCTION_MODULES.md`、`CURRENT_STATUS.md`、`MODIFICATION_GUIDE.md`。
- 修改函数：`generate_daily_charts._click_comparison_report_tab`、`_query_and_export`、`download_text_report`，`generate_weekly_charts.download_payload`；新增 `COUNTY_COMPARISON_REPORT_PATH` 和回归测试 `test_comparison_tab_waits_for_slow_iframe_without_reclicking`。
- 修改内容：页签后备路径改用带 `key` 的稳定选择器并只点击一次；点击前等待报表页签宿主初始化，点击后按目标子页路由和四个日期控件、查询、导出控件的明确状态等待。功能 10 的第 4 项优先直达目标子页，绕过不稳定首页壳和懒加载页签；写入本期、同期四个日期后触发输入事件并逐项回读验证，再查询和导出。保留原有“第 4 项失败时只重试第 4 项”和前 3 项归档复用行为。
- 验证结果：当前真实 DOM 中目标页签精确匹配数为 1，目标子页含 `#sdtDate`、`#edtDate`、`#sdtCompareDate`、`#edtCompareDate`、`#btnSearch`、`#btnExportExcel`。真实平台完整日期范围导出得到 65,536 字节有效 `.xls`，`parse_county_comparison` 解析出景德镇 4 个区县。`python -m py_compile generate_daily_charts.py generate_weekly_charts.py` 通过；`test_daily_charts.py` 与 `test_weekly_charts.py` 共 26 项测试通过。功能 10 `--download-only` 实跑中前 3 项从同日归档复用，第 4 项首次失败后只重试该项并成功，随后第 5 项继续完成；使用该完整归档离线重生成成功输出 3 个 Excel 和 7 张 PNG，无“生成失败”标记。
- 是否影响其他功能：不修改周统计公式、区县累计读取字段、其他周图数据口径或 Excel 模板；共享下载函数仅加强同比页面的路由/控件确认和日期写入验证，非同比报表保持原流程。

## 2026-08-08 - 噪声日历改为 7 月/8 月二维交叉表

- 本次问题/需求：原 8 月样图把日期、达标率、超标站点、有效站点和主要噪声源塞进同一日期格，不符合最终结构；改为列含指标、周一至周日、周统计，行按每个自然周固定重复 5 个指标，并同时生成 7 月和 8 月样图。本次暂不增加月统计区域。
- 实际修改文件：新增 `chart_runtime/noise_calendar_builder/build_july_august_cross_table.mjs`、`templates/噪声日历二维交叉表模板_2026年7月和8月测试.xlsx`；删除已被取代的 `chart_runtime/noise_calendar_builder/build_august_sample.mjs`；新增运行产物 `噪声日历图归档/2026-08-08/20260808_150829/`；同步修改 `docs/ai_context/AI_CONTEXT.md`、`FUNCTION_MODULES.md`、`DATA_FLOW.md`、`BUSINESS_RULES.md`、`MODIFICATION_GUIDE.md`、`CURRENT_STATUS.md`、`PROJECT_STRUCTURE.md` 和本文件。
- 实际修改函数/类：新增 `buildWeekSummaries`、`buildCalendarLayout`、`fillCalendarFormulas`、`colorCalendarDays`、`assertSavedCalendarValues`；保留并扩展 `findLatestSourceArchive`、`readStationWorkbook`、`classifyStationRow`、`mergeSourceRows`、`buildDailyRows`、`buildValidationRows`、`assertData`、`main` 等独立日历函数。未修改现有 Python 类或函数。
- 修改内容：7 月和 8 月分别建立二维日历工作表；每个自然周占 5 行，右侧周统计与达标率、超标站点、有效站点、主要噪声源行对应。周统计暂采用本月有效日达标率算术平均、超标站点数合计、已处理日期有效站点数算术平均；跨月和未到日期显示占位符且不进入周统计。最终工作簿同时保留日统计、站点级明细、验证记录和口径说明。
- 修改原因：匹配用户给定的二维交叉表参考版式，使横向能读取某一天各指标，纵向能比较一周同一指标，并为后续月统计区域预留清晰结构。
- 是否改变业务规则：没有改变每日有效性、平台状态优先、Ln 回退判定或单日达标率公式；新增的周统计仅属于噪声日历样图测试展示规则。
- 是否改变数据流：将独立样图读取范围从仅 8 月扩展到 7 月和 8 月，并新增周显示聚合；平台下载、正式噪声日报和周图数据流未改变。
- 是否影响其他功能：不影响。新脚本未接入 `briefing_launcher.py` 或 `noise_menu.py`，未修改 `noise_generate.py`、`generate_weekly_charts.py` 或正式模板。
- 验证结果：使用 `噪声每日图表归档/2026-08-08/20260808_075614/`，形成 266 个唯一站点-日，其中审核 252 条（7 月 217 条、8 月 1 日至 5 日 35 条），原始 14 条（8 月 6 日至 7 日），无重复。7 月 31 天和 8 月 1 日至 7 日均通过日历=日统计=站点级重算；周统计与 JSON 复算逐周一致；8 月 8 日以后和跨月日期均未进入周统计。导出前及重新打开最终工作簿后的公式错误扫描均为 0。最终 7 月 PNG 为 1238×955，8 月 PNG 为 1238×1122，所有工作表完成视觉核查。

## 2026-08-08 - 噪声日历图 8 月样图测试阶段

- 本次问题/需求：第一阶段只开发并验证一个 2026 年 8 月噪声日历样图；按 PM2.5/O3 日历风格压缩为小型单月图，每个日期格显示日期、当天达标率、超标站点数、有效站点数和主要噪声源。
- 实际修改文件：新增 `chart_runtime/noise_calendar_builder/build_august_sample.mjs`、`templates/噪声日历样图模板_2026年8月测试.xlsx`；新增运行产物目录 `噪声日历图归档/2026-08-08/20260808_143834/`；同步修改 `docs/ai_context/AI_CONTEXT.md`、`FUNCTION_MODULES.md`、`DATA_FLOW.md`、`BUSINESS_RULES.md`、`MODIFICATION_GUIDE.md`、`CURRENT_STATUS.md`、`PROJECT_STRUCTURE.md` 和本文件。
- 实际修改函数/类：新增 `findLatestSourceArchive`、`readStationWorkbook`、`classifyStationRow`、`mergeSourceRows`、`buildDailyRows`、`loadHistoricalZeroSamples`、`buildValidationRows`、`assertData`、`buildCalendarTemplate`、`fillCalendarFormulas`、`colorCalendarDays`、`main` 等；未修改现有 Python 类或函数。
- 修改内容：读取已有噪声日报审核段和最近两日原始段，形成按日期/站点唯一的 8 月混合明细；生成 `8月日历样图`、`日统计明细`、`站点级明细`、`验证记录`、`口径说明` 五个工作表；日历范围压缩为 `A1:G8`，每个日期为一个五行单元格；输出独立 Excel、裁去行列标题的 PNG 和 JSON 核查数据。
- 修改原因：先用单月真实数据验证每日统计规则、模板填充和截图链路，并按用户最新要求参考 PM2.5/O3 日历而不是较大的多行噪声测试模板。
- 是否改变业务规则：新增仅属于“噪声日历图（8 月样图测试阶段）”的规则；没有改变现有噪声日报、噪声周图、平台年报或空气质量图表规则。
- 是否改变数据流：新增一条只读既有 `噪声每日图表归档` 的独立数据流；没有修改平台下载链路或现有菜单调用。
- 是否影响其他功能：不影响。该脚本没有接入 `briefing_launcher.py` 或 `noise_menu.py`，也不调用/修改 `noise_generate.py` 和 `generate_weekly_charts.py` 的计算。
- 验证结果：以 `噪声每日图表归档/2026-08-08/20260808_075614/` 为输入，审核 35 条（8 月 1 日至 5 日）+ 原始 14 条（8 月 6 日至 7 日），合并后 49 个唯一站点-日。8 月 1 日至 7 日有效/达标/超标/达标率分别为 `7/6/1/85.7%`、`6/4/2/66.7%`、`6/5/1/83.3%`、`7/6/1/85.7%`、`7/5/2/71.4%`、`7/6/1/85.7%`、`7/6/1/85.7%`；日历、日统计、站点级重算全部一致。8 月 8 日至 31 日只显示日期。真实样本没有全部无效日或全部达标日，验证记录明确标为“无实际样本”，未造数据。历史原始 8 月 2 日、3 日的 Ln=0 达标记录在当前审核段已变为横线，最终按审核横线无效处理。公式错误扫描为 0；最终 PNG 为 980×756，五个工作表均完成视觉核查。

## 2026-08-08

- 本次问题/需求：修复噪声日报图 1 中达标站点声源占位符 `——` 在部分单元格显示为视觉分离的 `— —`。
- 实际修改文件：`noise_briefing/update_noise_template.ps1`、`docs/ai_context/CHANGELOG.md`。
- 实际修改函数/类：未修改 Python 函数或类；修改 `update_noise_template.ps1` 主流程的“写入一周站点夜间达标与声源表”代码块。
- 修改内容：读取模板正常占位符单元格 `E6` 的字体名称；仅当声源值严格等于 `——` 时，将目标声源单元格字体名称统一为该参考字体。真实声源不进入该分支。
- 修改原因：正常和异常单元格的值均为连续的 `U+2014 U+2014`，无空格；对齐均为水平/垂直居中，无分散对齐、两端对齐或缩进。异常单元格沿用了模板真实声源的宋体，宋体破折号在 Excel 截图中出现可见间隙，而正常占位符使用 `Times New Roman`。
- 是否改变业务规则：否。未修改是否达标判断、声源归因或达标率计算。
- 是否改变数据流：否。输入文件、payload 结构、模板和输出目录均未改变。
- 是否影响其他功能：不影响图 2、图 3、噪声周报或空气质量功能；图 1 中不达标站点的真实声源保持原值和原样式。
- 验证结果：以 2026-08-07 已归档工作簿为样本，原正常单元格 `E6` 和原异常单元格 `K6` 均显示连续 `——`，值仍为 `U+2014 U+2014`，字号和居中方式一致；`M6` 的“小汽车发动机”保持不变。修复前后 `week`、`annual`、`assessment` payload 完全一致，七个周达标率仍为 `1.0, 0.75, 1.0, 1.0, 0.0, 1.0, 1.0`。本机 Excel COM 在完整重生成时于初始化阶段返回 `RPC_E_SERVERFAULT`，因此最终视觉复核使用电子表格运行时对同一工作簿临时副本应用相同字体条件并渲染完成。

## 2026-08-07

- 初始化 `docs/ai_context/` 技术文档目录。
- 首次建立面向无项目上下文 AI 的项目技术文档。

本文件只记录本次文档初始化，不根据 Git 历史或归档内容编造过去的代码变更记录。
