# 景德镇环境质量简报自动化：AI 上下文入口

## 项目名称

景德镇市环境空气质量简报自动生成（当前 `VERSION.txt` 标记为 v16），同时包含省噪声监测平台的噪声日报和空气质量/噪声周报图表流程。

## 项目用途与使用场景

项目把监测平台导出的空气质量、区县、站点小时数据和噪声数据，整理为可发布的 Word 简报、文字短报、Excel 模板及 PNG 图表。典型使用场景是每天下载昨日数据并生成简报/每日五图，前一日 17 时生成未来三日预测，每周生成最近完整自然周的七图，并在平台会话失效时重新登录。

## 技术栈概览

- Python 脚本是主要业务实现；具体依赖见 `requirements.txt`。
- Playwright 负责空气质量平台、噪声平台和 Weather.com 的浏览器访问与导出。
- `openpyxl` 读取和写入 Excel，`python-docx`/`lxml` 生成和调整 Word，`Pillow` 处理图片。
- `requests` 访问 Open-Meteo、Weather.com 日夜湿度接口及模型/回测所需 HTTP 服务。
- `chart_runtime/` 使用 Node.js 脚本和 `@oai/artifact-tool` 更新 Excel 模板，并提供 PowerShell Excel/WPS 原生截图、模板更新和共享ChartObject导出脚本。
- 账号、验证码会话和预测设置保存在本机 `private/` 或 `noise_briefing/private/`，不是业务源码。

## 核心功能

1. 空气质量正式简报、昨日回顾、区县排名和文字短报。
2. 每日五图：年/月累计、四国控站小时热力图、PM2.5/O3 全省排名等。
3. 每周七图：城市周均及排名、四站周图、日历图、区县累计和噪声达标率；正式日历模板当前覆盖2026年8月至12月。
4. 噪声日报：省噪声平台数据下载、Excel 更新和三张图片；图1站点状态自动更新，主要噪声源由用户在Excel中手填并在重生成时保留。
5. 17 时 `evening_base`、07时前可选 `daily_preview`、次日上午 `daily_release`、天气留证、版本化预测台账和次日验证/回测；人读发布材料另行集中提供预测汇总、固定AI提示词、未来三日展开天气图和未来七日折叠概览图。
6. 平台登录/会话检查、统一下载中心和指定日期调试预览；空气与省噪声使用持久 storage state，声源平台按实际任务登录一次并在该 BrowserContext 内复用。
7. 独立噪声日历Excel：当前正式生成 2026 年 8 月大字4:3二维交叉表，并保留7月回归页；包含日/周/月统计、与噪声2图一致的年累计达标率、站点级追溯和主要噪声源人工填报联动，尚未接入正式菜单。
8. 顶层全套编排：主菜单 `[13]` 一次生成文字短报、每日五图和噪声日报，不包含完整Word简报；`[14]` 在每日全套成功后继续生成每周七图。两者只询问一次汇报日期并逐项汇总结果，原独立入口全部保留。

## 核心入口

- `START_BRIEFING.bat` -> `briefing_launcher.py menu`：空气质量总菜单。
- `START_BRIEFING.bat（主菜单功能2）` -> `noise_briefing/noise_menu.py`：噪声菜单。
- `tools/MAINTENANCE.bat（功能2）` -> `download_center.py`：只下载数据。
- `run_login.ps1`/`login_portal.py`：空气质量平台登录。
- `forecast_system.py`：预测模块的 `bootstrap`、`evening`、`daily`、`preview`、`sms` 子命令。

## 最重要的目录和文件

- 根目录 `briefing_launcher.py`：业务菜单、独立入口和每日/周报全套子进程编排。
- `output_directory.py`：最终图表生成成功后，非阻断地打开本次实际结果目录的共享工具；也供独立 Node 图表链路通过 CLI 复用。一键全套子进程可通过环境变量暂不逐项打开，最后由顶层统一打开一个结果目录。
- `generate_briefing.py`：空气质量昨日回顾、年累计和简报数据。
- `generate_daily_charts.py`：每日五图的下载、解析、模板 payload 和截图。
- `generate_weekly_charts.py`：每周七图和周噪声统计。
- `pollutant_source_policy.py`：空气污染物审核/原始时间段切分规则。
- `forecast_system.py`、`forecast_backtest.py`：预测、天气识别、三日/七日天气发布截图、版本化issue、核验和回测；正式daily不生成Word，Word只保留在独立调试预览能力中。
- `noise_briefing/`：噪声下载、计算、模板更新、声源平台和菜单。
- `chart_runtime/`：每日/每周 Excel 运行时脚本；`native_chart_export.ps1` 是正式ChartObject到PNG的共享WPS/KET导出能力。
- `chart_runtime/noise_calendar_builder/build_july_august_cross_table.mjs`：独立的 2026 年 8 月可编辑噪声日历Excel生成器，保留7月回归页。
- `templates/`：正式 Word、空气质量 Excel、周图和噪声模板。
- `forecast_data/`、`forecast_models/`：预测历史、气象历史、建议库和模型 JSON。
- `private/`、`noise_briefing/private/`：本机会话、凭据和预测设置。
- `每日简报归档`、`每日图表归档`、`每周图表归档`、`噪声每日图表归档`、`调试预览` 等：运行产物和证据，不是源码。

## 整体数据流

空气平台/噪声平台/Weather.com -> Playwright 或 HTTP 导出 -> 本次日期+时间归档目录 -> Python 解析、清洗和业务计算 -> JSON/CSV 中间数据 -> Excel 模板更新、PNG 截图、Word/文字输出。每周七图菜单把这条链明确拆为“在线准备/复用并检查材料”和“用户确认后只读当前归档生成”两阶段；第二阶段不访问平台。每日/周报全套只在这些既有链路之上串行编排，并不合并底层归档或数据。每日五图、周图本地生成和噪声日报只有在最终图表成功后才调用 `output_directory.py` 打开本次实际目录；独立运行时各自打开，一键全套时子任务静默、最后最多统一打开一个成功图表目录。独立噪声日历在可编辑Excel及统计JSON完成并通过复核后打开结果目录，正式结果不再生成PNG。材料准备和下载阶段不调用。预测把天气截图和当前污染状态送入固定模型：D-1保存不可覆盖base，D日上午重新运行同一模型并保存release，D+1只补验证字段；日期目录只提供 `前一日17时预测/`、`当日正式预测/` 两个人读入口，永久issue、时间运行证据和长期CSV留在 `forecast_data/`，不自动写正式Word。

## 模块关系

`briefing_launcher.py` 只负责编排；菜单 `[1]` 调用 `forecast_system.py evening`，`[2]` 调用 `forecast_system.py daily`，二者不生成正式Word；菜单 `[13]`、`[14]` 把同一 `report_date` 显式传给文字短报、每日图、噪声和周图正式CLI，不包含预测daily。登录中心的“登录可跨运行复用的平台”只登录空气与省噪声；声源单独测试入口保留，但不进入默认噪声日报。功能 10 先调用 `generate_weekly_charts.py --download-only`，材料齐全且用户确认后再以 `--existing-run-dir` 调用同一脚本，功能 11 也沿用该完全离线路径。空气质量计算由 `generate_briefing.py`、`generate_daily_charts.py`、`generate_weekly_charts.py` 分别完成。三者共享 `pollutant_source_policy.py` 的跨月切分。`forecast_system.py` 复用空气平台导出函数，独立完成特征、模型、天气识别、AQI反算、issue归档、核验；人读结果分别写入日期目录的 `前一日17时预测/` 与 `当日正式预测/`，技术台账写入 `forecast_data/`。`noise_menu.py` 默认编排 `noise_download.py` 和 `noise_generate.py`；`source_noise_download.py` 仅供人工核查或专项任务。周报另在 `generate_weekly_charts.py` 内解析噪声查询数据。独立噪声日历读取同次噪声日报归档生成可编辑工作簿和统计JSON。四条最终输出链路共享 `output_directory.open_output_directory`。

## 当前状态

代码包含日、周、噪声、预测、登录、下载中心和测试模块，且保留大量日期归档和诊断文件。运行仍依赖外部平台可用性、有效会话、模板文件和本机 Python/Node/Excel 环境；当前代码无法确认外部平台的稳定性或未来接口变化。版本号可见于 `VERSION.txt`，但 Python/Node 的具体版本无法从项目文件确认。

## 重要业务规则摘要

- 污染物统计由 `split_reviewed_and_raw_periods` 切分：截止日所在月始终原始；每月 1-9 日上月整月仍原始；每月 10 日起上月及更早用审核。
- 每日/简报年累计 PM2.5 使用有效日均值的算术平均；优良率为 `AQI>0 且 <=100 的天数 / 统计区间自然天数`。
- 每日/简报排名模拟 Excel `RANK.EQ`，PM2.5 升序、优良率降序。
- 周城市周均、周排名和四站周数据使用原始；区县累计使用平台区县累计同比原始报表；周日历遵循污染物源规则。
- 周日历只用目标月份日值计算汇总：PM2.5为算术平均，O3为 `PERCENTILE.INC` 口径P90；跨月领先日期只展示，不进入汇总。
- 噪声最近两个数据日原始、更早审核；Ln 超过类型 4/5/6/7 的 45/50/55/55 dB 限值即不达标，单站以自然日为分母，分区达标率为站点达标率算术平均。
- 独立噪声日历直接使用噪声日报生成的混合口径站点日报：平台状态优先，横线记录无效，状态缺失且 Ln 有效时才按限值重算；单日达标率为达标有效站点数除以有效站点数。周/月显示日达标率平均、超标站点合计和有效站点平均；年累计直接复用同次噪声2图的景德镇市夜间累计达标率。主要声源只允许人工填写，并由Excel按周/月去重汇总。该规则不能外推到现有噪声日报或周图。
- AQI 正式值由 PM2.5 和 O3 按代码中的 HJ 633 分段反算，不使用模型独立 AQI 预测值。

## 修改导航

先按用户需求定位 `MODIFICATION_GUIDE.md`。一般计算口径先看 `pollutant_source_policy.py`、`generate_briefing.py` 或 `generate_weekly_charts.py`；每日图模板/截图看 `generate_daily_charts.py` 与 `chart_runtime/`；噪声日报看 `noise_briefing/noise_generate.py`、`noise_download.py`；独立噪声日历Excel看 `chart_runtime/noise_calendar_builder/build_july_august_cross_table.mjs`。预测看 `forecast_system.py` 和对应 `forecast_models/*.json`。不要直接改归档文件来修复源码行为。

## 教学讲解与汇报规范（硬约束 · 精简清晰版）

本项目所有者是环境业务专家、正在系统学习编程的初学者。所有设计讲解、改动汇报与源码复盘**必须精简、直白、用表格定位**（同步见根目录 `LEARNING_PROGRESS.md` 第三节）：

1. **“3 列表格定位 + 分点详讲原因”排版**：
   - **表格只放 3 栏**：`| 文件与精确行号 | 改前 | 改后 |`（一眼在编辑器对上位置与字面变化）；
   - **表格外分点详讲（不塞进表格）**：用**带简短加粗小标题的分点**，把**① 业务场景与实际作用（用“用户平时怎么点开它 + 它帮用户干了什么”的大白话来写，绝不用“函数定义 + 菜单调用”这种干巴巴的术语一笔带过）**、**② 为什么这样改（指代必须明确，不说“这几处”，要直接写清哪一行防报什么错）**、**③ 结合新手基础的配套大白话讲解**讲透。
2. **逻辑真变时用“步骤骨架抽象 + 关键几行代码块”**：纯改名或改导入只看 3 列表 + 分点讲解，不重复抄未变函数体；只有内部逻辑真的变了，才先用 5 行左右步骤骨架抽象出前后流程差异，再贴关键变动的几行代码块对照。
3. **术语先说清业务线 + 大白话**：严禁直接甩 `OOXML`、`AST`、`SSOT`、`Mock` 等黑话；必须先说属于哪条业务线（每日五图/周图/简报/预测/噪声/登录），再用一句大白话讲清它实际在干什么。
4. **源码内必须补齐分支与关键步骤中文注释**：修改或新增函数时，在函数内部的 `if / for / except` 分支与关键步骤旁加上简明中文注释，说明**为什么需要这一步**。
5. **维护并查重 `docs/guides/Python语法库.md`**：凡用户追问过的 Python 语法（尤其 Side Question），解答后同步入库并标明真实源码出处；后续讲解先查该库，**已入库的语法不重复长篇解释**，把篇幅留给新语法和业务逻辑。
6. **函数上方简短中文导读注释（作为阅读代码工具）**：在 `def 函数名(...)` 正上方用**简短一行**（如 `# ── 标题：一句话说明作用 ──`）标明用途，不要写太长。

## 其他文档

- `PROJECT_OVERVIEW.md`：项目边界和输入输出总览。
- `PROJECT_STRUCTURE.md`：目录为什么存在及调用关系。
- `FUNCTION_MODULES.md`：按功能列出核心函数。
- `DATA_FLOW.md`：各条真实数据流水线和结构。
- `BUSINESS_RULES.md`：代码可以确认的业务规则。
- `TECH_STACK.md`：依赖、外部服务和启动方式。
- `CURRENT_STATUS.md`：已实现、部分实现和可确认的问题。
- `MODIFICATION_GUIDE.md`：按需求类型定位修改点和风险。
- `CHANGELOG.md`：本技术文档的初始化记录。
