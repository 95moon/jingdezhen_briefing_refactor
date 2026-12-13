# 景德镇简报系统独立审查 A

**2026 年 12 月 12 日 · 基准 `a44936ef62420d898929182f5bb746b4585a812a` · A 版 · 逐函数静态审查，供交叉复核**

## 先看结论

**优先看 A41、A42、A43。** 在隔离实验中，拒绝导入时预测历史已经被替换，空响应使旧气象文件变成空文件，一天辐射缺测能让三个目标的验证误差同时失效。三者都说明：应当先判断结果可不可用，再把它写入后续流程会读取的位置。没有证据说明真实历史已损坏或发布过错误预报。

从可读性看，最值得简化的是**同一个业务事实被不同代码反复解释**。例如周图准备和生成对同一份快照作出不同选择（A49），又如站名在一个函数里去掉空格，传到下一个函数又变回原字符串（A02）。维护时先找出哪个函数负责决定，再看下游是否沿用这个决定。城市原值核对、并发隔离、预测期次区分虽然占行数，却回答了维护者必须知道的问题。

学习代码简化可先看 **A29**，天气识别把同一个对象拆成左右两份，恰好说明哪些状态可以直接去掉。再看 **A01** 的锁，以及 **A34** 为什么两段很相似的舍入代码应当保留。涉及数据和结论的复核优先看 **A41–A45、A48–A51、A02–A09、A35、A36**。正式改动需要单独确认。各项中“先处理”表示可能改变数据或结论，“近期”表示应随相关模块处理，“按需”表示有明确外部需求再动。置信度针对源码判断，发生频率和历史影响均未知。

| 复核重点 | 可观察事实 | 优先验证 |
|---|---|---|
| 阅读直觉 | 锁的重入深度只被当成有或没有 | A01 内层退出后外层仍持锁 |
| 噪声 | 七站同样超标，加尾空格后 Python 达标率由 0% 变成 100% | A02、A12 站日主键与带标值 |
| 预测 | 0 至 10℃ 生成 5℃ 温差，零配对也能写出“一致” | A03、A04、A13 |
| 人工台账 | 单年导入可撤掉其他年的覆盖值，简报与图表取值路径不同 | A05、A06、A10 |
| 并发及复用 | 文件替换完整仍会丢更新，缓存重下后仍可指向损坏副本 | A07、A08、A09 |
| 预测历史与模型 | 导入被拒仍改写旧件，空响应截断旧件，缺辐射使误差失效 | A41–A43 拒绝前后文件摘要、模型数值 |
| 天气与期次 | 风速风向错配，日夜湿度串段，总述与明细冲突，相同端点误报变化 | A44–A47 原始小时、日夜分界、日期、区间 |
| 周图与简报 | 补缺改旧值、快照选择不一致、冲突行被覆盖、保存早于检查 | A48–A51 核对每次写入和失败后的文件 |
| 回测 | 留证重演和近月代理采用不同的日期范围 | A52 分开列出训练期内外样本 |

## 依据与边界

本地复核时为 `main@a44936e`，以上方完整提交号为准。`PROJECT_PROGRESS.md` 为 `20261212-02`，`LEARNING_PROGRESS.md` 为 `20261212-01`。工作区已有迁入资料和进度改动。P1-1 至 P1-4 已记录验收，P2 未启动。本版沿用迁入报告 A01–A40，补充 A41–A52，并在部分旧项下补充复核证据。52 项包括设计取舍和待确认规则，不能按 52 个已证实故障计。未查阅 B 稿或其他审查成果。此前对话已讨论过平台锁、Excel 和去重，不能视为完全盲审。

按 Git 清单检查 80 份代码文件。32 个非 tests、非 tools 的 Python 文件共 25,258 行，753 个函数定义（含方法及嵌套定义），另有 21 个 MJS、6 个 PowerShell、3 个批处理、1 个维护用 Python、16 个测试模块及包文件。根目录视觉诊断脚本计入范围。静态识别 307 个 test_ 方法，未执行测试套件。本次全文复读范围为上述 32 个 Python 文件中的全部函数体，其他脚本及测试的覆盖说明沿用迁入审查，不计入 753 项。没有访问真实配置、凭据、业务台账或线上平台，未进行真实下载、在用模型训练或 Excel/WPS 操作。

本地新增 11 组隔离实验，使用基准函数、合成输入与临时文件，包含合成数据拟合与预测、模拟响应和替代解析器。10 组对应 A41–A50，1 组补充 A37。A51、A52 为静态判断。迁入报告原有实验另计。实验只能证实指定条件下的行为，不能代替全套测试或生产验证。示例中的新接口是设计建议，未修改业务实现。

## 逐函数记录如何复核

[逐函数阅读记录](reading_progress_A.md) 覆盖 **753/753 个定义，待复读 0**。按文件、函数名和起止行与基准语法树逐项核对。迁入时 745 个定义行可直接核对，另 8 个定义行被遮蔽。共有 40 个函数范围含遮蔽行（含上述 8 项），已按基准源码核对逻辑，† 仅保留为历史标记。阅读表的“迁入初读”保留原判断，末列为本地阅读全文后的复核意见。全文阅读不等于所有分支已执行，未编号短评也不等于发现缺陷。

- **适合先学**　A29 删除无意义的左右分栏，A30 用截止日证明非空，A31 复用已有表达，A32 让错误提示符合调用时间。
- **需要对照试验**　A33 去掉中间刷新，A34 保留不同舍入。前者比较最终输出，后者专门构造两种规则会产生差别的输入。
- **交叉复核时需要实际反例**　A35 查上年补充段在年末是否必需，A36 查损坏的历史文件是否被保护，A37 核对分母，A38 查旧期次缺路径，A39 模拟框架失效，A40 同名并发发布。所有试验使用合成材料。
- **证据范围**　报告中的实验均限对应案例。具体历史是否发生、真实平台返回值、外部程序调用和业务统计口径仍需独立确认。每项加粗行依次给出类型、处理建议和置信度。

## 全文复读新增判断 A41–A52

以下沿用 A01–A40 的编号体系。# 后的数字对应阅读表。反例说明程序在给定条件下的表现，不推断历史上发生过多少次。建议片段是局部设计示例，未改业务实现。

### A41　年度预测历史在拒绝导入之前已经被替换

**确定缺陷 · 先处理 · 高 · 隔离复现**　`forecast_system.py` L1408–1496、6821–6823。这里处理的是重训使用的污染物历史 CSV，与 A05 的城市人工值文件不同。

```python
# L1483–1485
with output.open("w", encoding="utf-8-sig", newline="") as handle:
    writer = csv.DictWriter(handle, fieldnames=list(rows[0]))
    writer.writeheader(); writer.writerows(rows)
# L1494，审计文件也已写出
if len(missing) > max(10, len(rows) * 0.02):
```

合成历史 370 行，年度表新增一天，间隔缺 10 天时接受；改成缺 11 天时抛错，历史仍变成 371 行。后续天气下载和训练没走完，下次运行可能读到本次拒绝的序列。L1473 的最少行数检查在写入前，不能把所有失败都归为覆盖。

**建议与验证**　先算 `accepted = len(missing) <= max(10, len(rows) * 0.02)`，把状态和缺日清单作为本次尝试的证据。拒绝时退出；通过后写同目录临时件，关闭并复读，再替换正式文件。保留失败记录但不能把它当作已接受版本。用 10/11 天、少于 365 行、模拟写盘失败验证：拒绝时旧文件逐字节不变，成功时新行只出现一次。多文件一致性仍要单独处理。

### A42　ERA5 返回成功但内容为空，会清空旧气象文件

**确定缺陷 · 先处理 · 高 · 隔离复现**　`forecast_system.py` L1499–1536、5180–5181、6822–6823。

```python
# L1516–1517
daily = response.json().get("daily") or {}
dates = daily.get("time") or []
# L1533–1534
with output.open("w", encoding="utf-8-sig", newline="") as handle:
    writer = csv.DictWriter(handle, fieldnames=list(rows[0]))
```

模拟 HTTP 200，返回空对象或空日期数组，8 字节旧文件先被截成 0 字节，再因访问首行报 IndexError。503 在打开文件前退出，原件保留。只给日期则写成一张缺指标的表。传输成功、表有数据、指标可用是三项不同判断。

**建议与验证**　先做 `if not rows: raise ForecastError("ERA5 未返回日期，保留原文件")`，再核对日期唯一、请求范围、字段长度和必要列的可用性。对允许的缺测逐日留痕，按 A41 的方式发布。复测上述三类响应及乱序、重复日期、短列和完整响应；拒绝时旧件摘要不变。不要把个别允许缺测的观测当成整段下载失败。

### A43　一天辐射缺测能使三个预测目标的误差都失效

**确定缺陷 · 先处理 · 高 · 隔离复现**　`forecast_system.py` L281–288、1594、1606–1612、1632–1658、1696–1727、1758、3239–3270、3386–3462。

```python
# L1611，筛选条件不含 solar
if not weather or any(weather.get(k) is None for k in ("temp_mean", "wind_speed", "rh")):
    continue
# L1697，验证重新使用整列矩阵
return np.column_stack([np.ones(len(values)), (values - means) / scales]) @ coefficients
```

缺辐射时透过率返回 NaN。训练虽按目标选列，验证又将全列乘回系数；NaN 乘零仍为 NaN。训练段缺测还会污染该列的均值和标准差。预测端用训练均值回填输入，无法修复已经损坏的模型统计量。

370 天合成资料产生 340 个样本。完整对照三项目标 MAE 约 0.062、1.683、1.246；分别只让零基第 100 或 350 天缺辐射，三项 MAE 和近期偏差均变为 NaN，模型文件含 NaN。L3253 的非负截断得到三个 0，随后区间转整数报 ValueError。**实验停在区间计算，未生成正式零值预报。**

**建议与验证**　先在写模型前校验系数、均值、尺度、误差、区间和偏差均有限，并用 `json.dumps(payload, allow_nan=False)` 在打开目标文件前预检。分目标拟合和验证始终使用同一组选列；O3 的辐射缺测单独决定回退基线还是按训练段估计，不能擅自补零或删除三目标整日样本。测试训练段、留出段、整列缺失、真实零辐射和旧模型；检查失败时旧模型不变，成功时指标有限、区间有序。上线前应对比有效样本与基线误差。

### A44　风速和风向分别删空，导致跨小时配对

**确定缺陷 · 先处理 · 高 · 隔离复现**　`forecast_system.py` #304，L4793–4818、4833–4841、6423；数值输入与文字风向分别留存。

```python
winds = values("wind_speed_10m")
directions = values("wind_direction_10m")
# L4807–4808
weights = winds[:len(radians)]
east = fmean([weight * math.sin(angle) for weight, angle in zip(weights, radians)])
```

原数组等长不保证有效位置相同。合成 24 小时，前三小时风速为 10、30、空，风向为空、0°、180°，其余风字段为空。唯一同小时有效对为 30 与 0°（北），实际输出南，合成方向强度为 0.5。页面原文风向没有被改写。

**建议与验证**　用同一小时索引建立向量样本，例如 `pairs = [(speed[i], direction[i]) for i in indices if speed[i] is not None and direction[i] is not None]`。分子和权重分母都用这些对，单独算风速均值时仍可使用所有有效风速。无交集时明确缺测；最少有效小时数需业务确认。复测错位、无交集、静风和跨 360°，完整输入应与原计算一致。

### A45　白天缺湿度时，解析器把夜间值读了两次

**确定缺陷 · 先处理 · 高 · 隔离复现**　`forecast_system.py` #205、209、210，L1929–1946、2049–2124、3408 附近。

```python
day_match = re.search(r"白天.*?湿度\s*(\d+(?:\.\d+)?)%", normalized, re.S)
night_match = re.search(r"夜间.*?湿度\s*(\d+(?:\.\d+)?)%", normalized, re.S)
```

“白天 多云 夜间 湿度 90%”中，白天的匹配能跨过“夜间”。备用记录有白天 50%、夜间 90%，但合并函数只补空字段，误读的 90% 挤掉了正确的 50%。日均得到 90%，明确写出白天值的对照为 70%。是否用于预测还要看当天选用的 `model_weather`。

**建议与验证**　先用时段标题分段，再在段内找湿度。例如标题齐全且按顺序时，取 `day_text, _, night_text = text.partition("夜间")`，只在白天段匹配白天值。标题缺失或乱序时保留未识别状态，避免凭位置补猜。验证日夜各缺一项、两段都有、跨行、0% 和无标签输入，同时核对合并后字段来源。无需改变主备优先级。

### A46　整周降雨也会写成后期转好

**确定缺陷 · 近期 · 高 · 隔离复现**　`forecast_system.py` #265，L3663–3725；调用处 L5080、5333、6454。

```python
elif kinds[0] == "rain":
    overview = "前期降水过程较多，后期天气逐步转好"
```

6 月 1 至 7 日全为雨，降水概率 90%、最高 28℃、风速 10 km/h。只有一个雨组，明细说 1 至 7 日以降水为主，总述却称后期转好。关闭总述时不会输出这句。首组是雨只能说明起点，不能推出转折。

**建议与验证**　单组时可直接返回明细，例如 `if len(groups) == 1: return "预计，" + detail_text`。多组时只描述有证据的转折，末段又转雨时避免给出相反结论。用全雨、全热、雨转多云、雨转热又转雨、四组及主动省略总述验证。具体措辞由业务确认，保持原来的明细信息。

### A47　同一组区间从文件读回后被判为数值变化

**确定缺陷 · 近期 · 高 · 隔离复现**　`forecast_system.py` #314、319、325，L5598–5665、5727–5749、6367–6582。

```python
numeric_changed = any(
    base.get(key) != release.get(key)
    for key in ("pm25", "pm25_range", "o3", "o3_range", "aqi", "aqi_range")
)
```

把同一条预测与自身比较为 `none`。仅让基准经 JSON 保存再读回，三组区间端点均相同，却得到 `numbers_only`。原因是列表和元组直接比较不相等。它会误报数值变动，不能据此说等级改变或已触发人工改稿。没有重合日期时则是 A04 的另一种问题。

**建议与验证**　只对区间字段先检查两端是否为合法数值，再把列表和元组都转成元组。缺失、非法和真实零值分开处理，不把所有字段转成字符串。验收应覆盖 JSON 往返不变、单端点变化、等级变化、非法长度及无重叠日期；同时检查给人的复核建议。

### A48　为补一天缺口，旧归档会改掉已经保存的站日值

**覆盖行为已复现，允许范围待确认 · 先处理 · 高**　`generate_weekly_charts.py` #457 L580–711；`station_daily_ledger.py` #709 L59–122。

四站 1 月 1 日各有 32，缺 1 月 2 日。用替代解析器让历史候选文件返回两天的 17、18，基准准备、合并、保存和取值逻辑运行后，首日四站都变成 17，留下 4 条变更记录，无下载。触发导入的是缺口，交给合并函数的却是整个区间。实验未验证真实归档格式，也不能判定 17 与 32 哪个更权威。

**建议与验证**　将“填缺”和“刷新”明确分开。填缺时按站和日期筛选，如 `if (station, day) in missing_keys`，每次导入后重算缺口；同一天其他站已有值也受保护。若业务允许刷新，单独比较来源和版本，记录新旧值及理由。验证单站缺失、整日缺失、两个归档互相冲突、重复导入。只填缺的代价是历史更正需要走显式刷新。

### A49　周图检查说城市材料可用，生成时却选择另一份文件

**限定场景成立 · 近期 · 高 · 隔离复现**　`generate_weekly_charts.py` #480、491，L1762–1779、2322–2338。

准备检查在有效值快照解析失败时尝试来源层；已有目录生成遇到 `if city_effective_snapshot_path.is_file():` 就读取有效值，只有文件不存在才进入 `elif city_snapshot_path.is_file():`。用 2026-01-05 汇报、一座合成城市、覆盖上周的完整来源层及内容为 `{}` 的有效值文件，检查中的城市项为 True，生成分支报口径不匹配。实验限定了材料清单和日期函数，未跑完整七图。

**建议与验证**　两处共用一次选择逻辑，明确返回所选层、路径、校验结果和失败原因。默认让损坏的有效值快照阻断准备，避免静默丢失人工确认；是否可退到来源层由业务决定。测试两份都好、有效值坏、有效值缺、仅来源层坏、两份都缺。检查和生成应给出同一选择或同一阻断理由，生成时仍要防文件被替换。

### A50　先转成日期字典，后面的查重已看不到源表冲突

**限定场景成立 · 先处理 · 高 · 隔离复现**　`generate_briefing.py` #346、348、353、359，L654–679、721–745、859–865、1076、1261。

```python
# L740，重复键的上一条已被覆盖
result[city][item.observation_date] = {
    "pm25": item.pm25,
    "o3": existing.get("o3"),
    "aqi": item.aqi,
}
```

读表按城市追加记录，写台账前的转换按日期赋值。传入同一城市同一天的 10、99，得到 99，交换顺序得到 10。汇总时的查重仍有意义，但不能恢复建字典时丢失的行。本例验证转换层，未证明平台实际返回重复行。日图 `generate_daily_charts.py` L470 附近的日期赋值也应检查输入约束。

**建议与验证**　同一来源内在赋值之前检查 `if item.observation_date in result[city]`，报告城市、日期和两条来源位置。异值停止写入；完全相同行是否合并需确认。不同来源的同日值仍按现有分层处理。验证顺序互换、相同重复、跨城同日、同城不同来源及正常单行。拒绝时旧台账不变。

### A51　国控站清单不一致时，后一个分段已经保存

**写入顺序确定，影响取决于分段 · 先处理 · 高 · 静态**　`generate_weekly_charts.py` #472 L1395–1496。

```python
save_city_daily_ledger(ledger_path, ledger)
downloaded_files.append(str(downloaded.resolve()))
if national_stations and national_stations != stations:
    raise WeeklyChartError("城市日值补下载使用的国控站清单不一致。")
```

当第二段返回不同站点清单并成功写盘时，异常不能撤销该次保存。即使解决 A07 的并发问题，单次运行仍有这个顺序问题。没有用实际台账复现，也不假定历史站点发生过变更。

**建议与验证**　下载解析后先比清单，再合并和保存。若允许分段续跑，明确告知已接受的段；若整批必须一致，先在副本上完成全部检查，最后一次保存。后者增加内存和失败后的重复工作。模拟第二段清单不同、相同、仅顺序不同和中途失败，检查磁盘内容及重试。是否忽略站点顺序须确认。

### A52　固定模型回测收紧了近月起点，留证重演仍遍历历史目录

**说明范围过宽，样本重叠待核 · 近期 · 高 · 静态**　`forecast_backtest.py` #137 L580–605、`archived_weather_replay` L349–373。

```python
published = published_forecast_comparison(actuals)
archived = archived_weather_replay(actuals, model)
proxy = near_month_proxy_replay(actuals, model, weather_by_day, effective_start, actual_end)
```

近月代理起点取请求日与训练截止次日中的较晚者。留证重演限制了每期可见的污染物历史，却没有按同一起点过滤归档，当前模型本身仍可能训练过目标日。正式预测核对比较的是当时发布的记录，不能套用当前模型的训练界限。仅凭 L601 的说明无法认定所有样本都在训练期外。是否实际重叠取决于归档日期。

**建议与验证**　分别列出三条路径的样本起止、期次数和目标日数。留证重演显式标记 `target_day <= training_end`，将训练期内的诊断结果与期外评价分列；严格按发布时间模拟时还要界定模型当时是否可得。用训练截止前、当天、次日和跨界三日期次测试，保留正式发布历史。与 A15 的日期文案和 A37 的分母一起核对。

## 逐函数补充判断 A29–A40

### A29　天气识别已拒绝错位，仍把一行拆成左右两份

**阅读障碍 · 近期 · 高**

`forecast_system.py` L3157–3165 · `weather_rows_with_audit_from_vision_raw`

```python
# 旧版提示词可能在“今天”标签被裁掉时形成“左右列错位”：
# 日期/天气/降水取自第N行，而温度/风取自第N-1行。Weather.com完整
# 十日区域通常返回至少10行；只有前7个日期均严格呈reference+1、
# reference+2……时才自动修复，避免对任意裁剪图盲目移位。
check_count = min(7, len(parsed))
legacy_shift = (
    len(parsed) >= 10
    and check_count >= 3
    and all(
```

`forecast_system.py` L3170–3174 · `weather_rows_with_audit_from_vision_raw`

```python
if legacy_shift:
    raise ForecastError(
        "天气识别结果出现左右列错位：日期/天气与温度/风不属于同一横行。"
        "该结果已被拒绝，必须使用保留的原始截图重新识别，禁止自动生成简报。"
    )
```

`forecast_system.py` L3183–3193 · `weather_rows_with_audit_from_vision_raw`

```python
    records = [
        (item, item, assigned_day)
        for (item, _label_day), assigned_day in zip(parsed, assigned_days)
    ]

rows = []
for left_item, right_item, assigned_day in records:
    if assigned_day is None:
        continue
    low = number(right_item.get("low_temperature"))
    high = number(right_item.get("high_temperature"))
```

这是最贴近本轮目标的一处。读者需要追踪 parsed、assigned_days、records、left_item、right_item，注释还暗示系统会自动移位。实际进入计算时左右永远是同一对象。长度至少 10 时，min(7, len(parsed)) 必然为 7。保留拒绝错位、首行校验、单位换算和留证，删除已经失去作用的数据搬运。

建议写法

```python
if len(parsed) >= 10 and all(
    parsed[i][1] == reference + timedelta(days=i + 1) for i in range(7)
):
    raise ForecastError('天气识别结果出现左右列错位，请重新识别')
if parsed and parsed[0][1] not in (None, reference):
    raise ForecastError('请重新截取包含今天的完整预报')
rows = []
for item, day in parsed:
    if day is None:
        continue
    low = number(item.get('low_temperature'))
    # 其余字段同样只从 item 读取，沿用原有转换和留证。
```

**验证和取舍**　用原函数和简化循环在隔离环境比较，从 1 日起的 7、10 行结果及审计字典相同，6 行、从 2 日起的 7、10 行都被拒绝。未对照异常全文，实施时保留原提示。七个不同日期是否必须连续是另一个业务决定。

### A30　截止日已经保证有有效值，可以删掉哪一道检查

**防御性设计 · 近期 · 高，限有限数**

`generate_briefing.py` L872–880 · `calculate_summaries`

```python
pm25_values = [
    item.pm25
    for item in city_records
    if item.pm25 is not None and item.pm25 > 0
]
aqi_values = [
    item.aqi
    for item in city_records
    if item.aqi is not None and item.aqi > 0
```

`generate_briefing.py` L885–894 · `calculate_summaries`

```python
target = target_rows[0]
if (
    target.pm25 is None
    or target.aqi is None
    or target.pm25 <= 0
    or target.aqi <= 0
):
    raise BriefingError(f"{name}在 {end_date} 的 PM2.5 或 AQI 尚未形成有效值。")
if not pm25_values or not aqi_values:
    raise BriefingError(f"{name}没有足够的年度有效数据。")
```

calculate_summaries 从同一批记录筛出正值，又要求截止日两项为正。只要输入为有限数或 None，截止日就是两个列表都非空的证据。NaN 是反例，它既不大于零也不小于等于零。Excel 解析有有限数过滤，但还要考虑台账转换及直接调用。

建议写法

```python
if not (target.pm25 is not None and target.pm25 > 0
        and target.aqi is not None and target.aqi > 0):
    raise BriefingError(f'{name} 截止日缺少有效 PM2.5 或 AQI')
# 不再检查两个年度列表是否为空。
```

**验证和取舍**　保留日期唯一性、缺日与截止日检查。覆盖只有一天、前几天缺值、截止日为零、None、NaN。无穷大应由输入边界排除。沿用 tests/test_briefing.py 年度分母测试。

### A31　一句话中的浓度显示已经有现成函数

**局部重复 · 近期 · 高**

`generate_briefing.py` L926–931 · `make_sentence`

```python
def make_sentence(target: CitySummary) -> str:
    pm25_text = (
        str(int(target.target_pm25))
        if target.target_pm25.is_integer()
        else f"{target.target_pm25:g}"
    )
```

`generate_briefing.py` L941–942 · `format_concentration`

```python
def format_concentration(value: float) -> str:
    return str(int(value)) if value.is_integer() else f"{value:g}"
```

城市和县区段落都要隐藏整数的小数尾部。当前两个分支逐字相同。直接复用同文件的 format_concentration，保留年度均值固定一位的要求。

建议写法

```python
pm25_text = format_concentration(target.target_pm25)
```

**验证和取舍**　比较 20.0、20.5 和多位小数的完整简报文本。不要把年度均值也替换掉。

### A32　上午预测失败却提示检查 17 时数据

**命名与诊断 · 近期 · 高**

`forecast_system.py` L3465–3469 · `build_evening_same_day_proxy`

```python
def build_evening_same_day_proxy(run_day: date, partial: dict) -> dict:
    pm25 = number(partial.get("pm25_partial_mean"))
    o3 = number(partial.get("o3_partial_max_8h"))
    if pm25 is None or o3 is None:
        raise ForecastError("17时临近数据缺少PM2.5或O3临时值。")
```

`forecast_system.py` L3504–3505 · `predict_days_from_daily_observations`

```python
proxy = build_evening_same_day_proxy(run_day, partial)
proxy["status"] = "当日上午临时代理值，不写入正式历史"
```

`forecast_system.py` L3547 · `predict_days_from_evening_observations`

```python
proxy = build_evening_same_day_proxy(run_day, partial)
```

上午和傍晚都需要当日临时浓度。上午调用成功后立即覆盖傍晚状态，但失败时已经抛出 17 时错误。建议把共同构造函数改名为 build_same_day_proxy，错误只说明缺哪项，时次由知道时次的调用处提供。

建议写法

```python
if pm25 is None or o3 is None:
    raise ForecastError('当日临近数据缺少 PM2.5 或 O3 临时值')
```

**验证和取舍**　上午短窗和傍晚完整窗各测一次缺值及成功路径。保持上午替换当日、傍晚预测次日的差别。同步检查外部按旧名字导入的调用。

### A33　污染物区间定稿后再统一刷新 AQI

**重复计算 · 近期 · 高，限当前调用链**

`forecast_system.py` L3380–3383 · `smooth_similar_day_ranges`

```python
    left[f"{key}_range"] = common
    right[f"{key}_range"] = common
apply_pollutant_linked_aqi(left)
apply_pollutant_linked_aqi(right)
```

`forecast_system.py` L3445–3451 · `predict_days`

```python
apply_pollutant_linked_aqi(result)
results.append(result)
next_history = {
    "date": item.day.isoformat(),
    "pm25": base_center["pm25"], "o3": base_center["o3"],
    "aqi": max(0.0, base_center["aqi"]),
}
```

`forecast_system.py` L3460–3462 · `predict_days`

```python
smooth_similar_day_ranges(results)
synchronize_pollutant_linked_aqi(results)
return results
```

predict_days 在单日生成、相邻平滑和最终同步三处刷新派生字段。平滑判断只读取天气、污染物中心和区间，递推用 base_center。三天都相似且满足阈值时调用 3+4+3 次。保留最终三次足以覆盖当前路径。

建议写法

```python
smooth_similar_day_ranges(results)
synchronize_pollutant_linked_aqi(results)
return results
```

**验证和取舍**　保留最后一步。查外部是否单独调用平滑函数并要求同时更新 AQI。用 tests/test_forecast_system.py 的最终区间测试加三日连锁样例，对照逐日中心、区间、首污、类别和下一日输入。不要同时改平滑顺序。

### A34　两个舍入函数只差一个常量，建议保留

**合理取舍 · 保留 · 高**

`generate_daily_charts.py` L750–757 · `_round_one_half_up`

```python
def _round_one_half_up(value: Decimal) -> float:
    """模拟 Excel ROUND(..., 1) 的五入规则。"""
    return float(value.quantize(Decimal("0.1"), rounding=ROUND_HALF_UP))


def _round_pm25_mean(value: Decimal) -> float:
    """复现原模板 PM2.5 均值的“五成双”修约公式。"""
    return float(value.quantize(Decimal("0.1"), rounding=ROUND_HALF_EVEN))
```

同比变化模拟 Excel ROUND，PM2.5 均值按模板五成双。看上去重复，名字和注释却能让维护者在计算现场看见差异。后者可加 half_even 提示，但不值得为统一形式新增策略类。

建议写法

```python
value = Decimal('12.25')
assert _round_one_half_up(value) == 12.3
assert _round_pm25_mean(value) == 12.2
```

**验证和取舍**　已用原函数和十进制输入得到上述两个值。对应 tests/test_daily_charts.py 的 test_current_pm25_uses_template_round_half_even。

### A35　噪声整批下载在闰日和年末构造无效日期

**缺陷 · 先处理 · 高**

`noise_briefing/noise_download.py` L881–887 · `download_assessment_ranges`

```python
def download_assessment_ranges(page: Page, report_date: date, archive: Path) -> list[Path]:
    cutoff = report_date - timedelta(days=1)
    current_start = date(cutoff.year, 1, 1)
    reviewed_end = cutoff - timedelta(days=2)
    raw_start = max(current_start, cutoff - timedelta(days=1))
    previous_start = date(cutoff.year - 1, cutoff.month, cutoff.day) + timedelta(days=1)
    previous_end = date(cutoff.year - 1, 12, 31)
```

`noise_briefing/noise_download.py` L963–970 · `download_assessment_previous`

```python
def download_assessment_previous(page: Page, report_date: date, archive: Path) -> Path:
    cutoff = report_date - timedelta(days=1)
    try:
        previous_cutoff = date(cutoff.year - 1, cutoff.month, cutoff.day)
    except ValueError:
        previous_cutoff = date(cutoff.year - 1, 2, 28)
    previous_start = previous_cutoff + timedelta(days=1)
    previous_end = date(cutoff.year - 1, 12, 31)
```

`noise_briefing/noise_download.py` L1014–1015 · `main`

```python
if options.only in {"assessment", "all"}:
    completed.extend(download_assessment_ranges(page, options.report_date, archive))
```

`noise_briefing/noise_generate.py` L841 · `main`

```python
previous = find_one(input_dir, "站点日报_审核_上年后续_*.xlsx")
```

`noise_briefing/noise_menu.py` L539–546 · `latest_complete_archive`

```python
has_fixed = all(
    any(candidate.glob(pattern))
    for pattern in (
        "功能区年报_审核_*.xlsx",
        "站点日报_审核_上年后续_*.xlsx",
    )
)
if has_raw and has_reviewed and has_fixed:
```

整批入口直接回退年份，单独下载上年段却有闰日处理。隔离执行原日期段，汇报日 2024-03-01 抛 ValueError。2025-01-01 得到 2024-01-01 至 2023-12-31，L730–731 会拒绝。2025-03-01 对照得到 2024-02-29 起。建议先确定上年同期的闰日口径，按已有单项路径把 2 月 29 日映射到 2 月 28 日。

建议写法

```python
def previous_tail(cutoff):
    try:
        previous = cutoff.replace(year=cutoff.year - 1)
    except ValueError:  # 有效日期回退一年，闰日需单独处理
        previous = cutoff.replace(year=cutoff.year - 1, day=28)
    start = previous + timedelta(days=1)
    end = date(previous.year, 12, 31)
    return (start, end) if start <= end else None
```

**验证和取舍**　用假下载器核对整批和单项生成完全相同的日期。若年末为空段，生成器、菜单归档完整性和上年统计都要理解无需该文件，其他日期仍要拒绝缺件。禁止用空 Excel 假装下载成功。

### A36　声源旧台账读坏后会被当成空表写回

**数据保全 · 先处理 · 高，限该声源更新路径**

`noise_briefing/source_noise_download.py` L356–362 · `summarize_source`

```python
if SOURCE_LEDGER.is_file():
    try:
        loaded = json.loads(SOURCE_LEDGER.read_text(encoding="utf-8"))
        if isinstance(loaded, list):
            existing = [item for item in loaded if isinstance(item, dict)]
    except Exception:
        existing = []
```

`noise_briefing/source_noise_download.py` L368–373 · `summarize_source`

```python
for item in records:
    merged[f"{item['date']}|{item['site']}"] = item
SOURCE_LEDGER.parent.mkdir(parents=True, exist_ok=True)
SOURCE_LEDGER.write_text(
    json.dumps(
        sorted(
```

`noise_briefing/source_noise_download.py` L405 · `main`

```python
result = summarize_source(excel_path, output_dir)
```

summarize_source 只把本次下载的声源并入旧记录。读失败就清空历史，文件顶层不是列表也会走空表路径。只要后续写入成功，旧内容就被替换。这里讨论 source_noise_ledger.json，不能据此断言人工确认表也会被覆盖。

建议写法

```python
existing = []
if SOURCE_LEDGER.is_file():
    loaded = json.loads(SOURCE_LEDGER.read_text(encoding='utf-8'))
    if not isinstance(loaded, list) or not all(isinstance(x, dict) for x in loaded):
        raise SourceDownloadError('声源台账格式异常，已停止合并')
    existing = loaded
```

**验证和取舍**　缺文件允许首建。旧文件截断、根节点错误、缺站日键时停止写入并校验原字节不变。调用边界可将读取和解析错误转换为带路径的 SourceDownloadError。正常合并再用同目录临时文件替换，并发另看 A07。

### A37　回测的样本数无法说明每个指标算了多少条

**统计解释 · 近期 · 高**

`forecast_backtest.py` L488–498 · `summarize`

```python
summary = {"数据组": group, "提前天数": lead, "样本数": len(items)}
for prefix in ("PM2.5", "O3", "AQI"):
    errors = [
        float(item[f"{prefix}误差(预测-真实)"])
        for item in items if item[f"{prefix}误差(预测-真实)"] is not None
    ]
    hits = [item[f"{prefix}区间命中"] for item in items if item[f"{prefix}区间命中"]]
    summary[f"{prefix}平均绝对误差"] = round(fmean(abs(value) for value in errors), 2) if errors else None
    summary[f"{prefix}平均偏差"] = round(fmean(errors), 2) if errors else None
    summary[f"{prefix}区间命中率(%)"] = (
        round(sum(value == "是" for value in hits) / len(hits) * 100, 1) if hits else None
```

`forecast_backtest.py` L559–564 · `_summary_text`

```python
    return f"{group}：无可用样本。"
return (
    f"{group}（{row['样本数']}条）：PM2.5 MAE {row['PM2.5平均绝对误差']}，"
    f"O3 MAE {row['O3平均绝对误差']}，AQI MAE {row['AQI平均绝对误差']}；"
    f"区间命中率分别为{row['PM2.5区间命中率(%)']}%、"
    f"{row['O3区间命中率(%)']}%、{row['AQI区间命中率(%)']}%。"
```

分组行数、有效误差数和区间可判数不同。合成同组同提前期两行，只有第一行有 PM2.5 误差 4，全部缺命中。原函数返回样本数 2、MAE 4.0、命中率 None。此处 MAE 算法正确，文字直接插值会显示 None%。

建议写法

```python
summary[f'{prefix}误差有效数'] = len(errors)
summary[f'{prefix}区间可判数'] = len(hits)
# 展示时先判断缺失，再添加百分号。
rate_text = '无可判样本' if rate is None else f'{rate}%'
```

**验证和取舍**　保留原样本数字段以兼容表格，新增各指标分母，检查 Excel 列顺序和文本。补测全部未命中时为 0%，不得和缺样本混淆。现有 test_summary_uses_absolute_error_and_signed_bias 可作起点。

**补充复现：残差校正的理由也要能核对。** `forecast_system.py` #176 L884–948，输入 `[2.0, 2.0]`，最少样本 5、窗口 10、上限 3。两半同号，95% 区间为 [2, 2]，实际未启用校正，理由却为“前后半段残差方向不一致”。L933 判断了样本数，L944–945 生成理由时遗漏这一条件。建议先说明样本不足，再依次判断区间与方向；用 2 条、刚满 5 条、跨零和异号样本同时验证数值和说明。只需修正解释，不应借此改变启用门槛。

### A38　草稿缺材料目录时会在当前目录找文件

**默认值缺陷 · 近期 · 高，旧期次条件触发**

`forecast_system.py` L6622–6625 · `_draft_advice_material`

```python
material_dir = material_dir or Path(str(evening.get("publication_material_directory") or ""))
if not material_dir.is_dir():
    material_dir = DAILY_ARCHIVE_ROOT / publication.isoformat() / EVENING_ARCHIVE_DIR
preview = material_dir / BRIEFING_PREVIEW_FILE
```

`forecast_system.py` L6733 · `run_draft`

```python
advice_intro, advice_body = _draft_advice_material(publication, evening)
```

旧期次未带 publication_material_directory，且调用者没有显式传参时，Path('') 就是当前目录。隔离临时目录运行原选择逻辑得到点号，归档回退未执行。可能显示占位或误取同名材料。新期次正常提供目录，不推断历史已受影响。

建议写法

```python
stored = evening.get('publication_material_directory')
if material_dir is None and stored:
    material_dir = Path(stored)
if material_dir is None or not material_dir.is_dir():
    material_dir = DAILY_ARCHIVE_ROOT / publication.isoformat() / EVENING_ARCHIVE_DIR
```

**验证和取舍**　当前目录和对应归档各放不同模拟文案，验证显式路径、存档路径、缺字段、失效路径、两处都缺时的优先级。仍要保留待人工确认占位。

### A39　无法观察报表状态时不应判定查询已结束

**异常处理 · 近期 · 中高**

`generate_daily_charts.py` L1564–1569 · `_wait_for_report_idle`

```python
while time_module.monotonic() < deadline:
    busy = False
    for current_scope in (scope, page):
        try:
            if current_scope.locator(".blockUI:visible, .blockMsg:visible").count():
                busy = True
```

`generate_daily_charts.py` L1578–1582 · `_wait_for_report_idle`

```python
    except Exception:
        continue
if not busy:
    page.wait_for_timeout(300)
    return
```

若框架和页面探测都抛异常，busy 仍为 False。等待函数正常返回，后续导出可能过早。若只有子框架失效，父页面没有遮罩也不能证明目标框架已空闲。实际是否导出旧表还受后续校验影响。

建议写法

```python
try:
    busy = report_is_busy(scope) or (scope is not page and report_is_busy(page))
except PlaywrightError as exc:
    last_error = exc
    # 在原超时范围内重试，必要时重新定位框架
    page.wait_for_timeout(300)
    continue
if not busy:
    return
```

**验证和取舍**　示意中 report_is_busy 封装原两种信号，PlaywrightError 指对应库异常。用假页面覆盖探测全失败、先失败后忙再空闲、页面关闭。永久错误应尽快报告，短暂重绘可重试，保留最终失败原因。

### A40　永久期次先查存在再普通写入，并发时仍可能覆盖

**并发边界 · 近期 · 高，触发概率待核**

`forecast_system.py` L371–378 · `save_immutable_issue`

```python
issue_dirs = issue_directories(output_dir)
for directory in issue_dirs:
    existing = directory / f"{issue_id}.json"
    if existing.exists():
        raise ForecastError(f"预测历史已经存在，禁止覆盖：{existing}")
target = issue_dirs[0] / f"{issue_id}.json"
write_json(target, payload)
return target
```

`forecast_system.py` L291–293 · `write_json`

```python
def write_json(path: Path, value: object) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(value, ensure_ascii=False, indent=2), encoding="utf-8")
```

新旧目录查重保护顺序重复写。两个发布者若生成相同 ID 且都通过检查，普通 write_text 仍可能覆盖。与 A07 的合并台账问题不同，此处要求同名文件只允许一个创建者。

建议写法

```python
target.parent.mkdir(parents=True, exist_ok=True)
content = json.dumps(payload, ensure_ascii=False, indent=2)
try:
    with target.open('x', encoding='utf-8') as stream:
        stream.write(content)
except FileExistsError as exc:
    raise ForecastError(f'预测历史已经存在，禁止覆盖：{target}') from exc
```

**验证和取舍**　保留跨目录检查。独占创建只解决同名竞争，进程中断仍可能留半份文件，若读者要求一次可见应另设计完整发布。扩展测试 test_immutable_issue_cannot_be_overwritten，用屏障让两个写入者同时通过检查。

**补充静态判断：单进程也有恢复问题。** `forecast_system.py` #325 L6533–6536 先保存正式期次再写文字和报告。若后续失败，L6379–6381 会拒绝重复发布。建议保留不可覆盖限制，另提供从已保存期次补齐材料的路径，核对期次标识和输入证据，不能重新预测后冒充原稿。模拟报告写入失败后重试，检查期次内容不变、缺件可恢复。

## 基础判断 A01–A28

### A01　平台锁需要记住哪些平台已持有

**可读性 · 近期 · 高**

`platform_access_lock.py` L72–77 · `_depths`

```python
def _depths() -> dict[str, int]:
    depths = getattr(_THREAD_STATE, "depths", None)
    if depths is None:
        depths = {}
        _THREAD_STATE.depths = depths
    return depths
```

`platform_access_lock.py` L138–144 · `platform_access`

```python
if depths.get(platform, 0):
    depths[platform] += 1
    try:
        yield
    finally:
        depths[platform] -= 1
    return
```

从调用方读起。platform_access 持有同平台 RLock，最外层申请操作系统锁，内层只借用。L165–168 的查询只取真值。仓内无代码需要区分深度 2 和 3。depths 让读者先猜“谁的深度”，再追踪三次赋值。这里可以删掉计数这个概念。直接删除线程隔离或首次初始化会破坏新线程行为。

先看下面的内层分支。每个线程保留一份集合，只有获得文件锁的外层才添加和移除平台。用 held_platforms 指明集合内容，查询函数也只判断成员。

建议写法

```python
def _held_platforms() -> set[str]:
    if not hasattr(_THREAD_STATE, "held_platforms"):
        _THREAD_STATE.held_platforms = set()
    return _THREAD_STATE.held_platforms

# 在原有 with _LOCAL_LOCKS[platform] 内
held = _held_platforms()
if platform in held:
    yield
    return
# 首次进入时仍申请文件锁，外层负责 add、清理和释放。
```

**验证和取舍**　在隔离环境中给原函数与集合草案换上记事件的假文件锁。三层同平台嵌套、内层异常外层捕获、另一线程查询、嵌套另一平台、最终退出均通过，两个版本都只申请了两次文件锁，各释放一次。未测真实 Windows 文件锁。此简化只适用于当前同步、按栈退出的 with 结构。补 tests/test_platform_access_lock.py L146 的三层嵌套、内层抛错被外层捕获、外层退出后查询为假、不同线程隔离。保留 L91–113 失败关闭及 L158–162 解锁后关闭。另有时间边界，L134 的本地锁等待发生在文件锁计时前，若承诺总超时才需要共享截止时间。

### A02　周报站名检查后没有把规范值交给统计

**计算缺陷 · 先处理 · 高**

`generate_weekly_charts.py` L986–989 · `parse_noise_query_rows`

```python
site = str(record["站点"] or "").strip()
if site not in JDZ_NOISE_SITES:
    continue
day = parse_exported_date(record["时间"])
```

`generate_weekly_charts.py` L1104–1107 · `calculate_noise_rates`

```python
for row in rows:
    day = parse_exported_date(row.get("时间"))
    if row.get("站点") != site or day is None or not year_start <= day <= cutoff:
        continue
```

parse_noise_query_rows 把时间、站点类型和 Ln 写回 record（L997–1003），漏了站名。merge_noise_records 用原字符串去重。validate_noise_coverage L1047–1050 又 strip，统计时却按原值比较。用 1 月 1 日七个站、类型 4、Ln=56 构造单日输入，直接调用 calculate_noise_rates，四区从全 0% 变成全 100%，唯一变化为站名末尾一个空格。漏掉的超标没从分母同步扣除。PowerShell 周表 L1231–1248 和 L1431–1449 还有独立核对，不能断言错误一定能进入最终图片。

建议写法

```python
site = str(record["站点"] or "").strip()
if site not in JDZ_NOISE_SITES:
    continue
record["站点"] = site
record["时间"] = day.isoformat()
```

**验证和取舍**　在解析入口统一一次。加入 tests/test_weekly_charts.py L1291、1326、1358 附近，覆盖尾空格、全角空格、同站同日原始与审核重叠、单站断网。规范化后同一来源内出现冲突应显式报告，跨来源保留原始优先。

### A03　温差把真实的零度当成缺测

**特征缺陷 · 先处理 · 高**

`forecast_system.py` L1578–1582 · `build_feature`

```python
temp_mean = number(weather.get("temp_mean"))
low = number(weather.get("temp_min"))
high = number(weather.get("temp_max"))
if temp_mean is None and low is not None and high is not None:
    temp_mean = (low + high) / 2
```

`forecast_system.py` L1588 · `build_feature`

```python
float(temp_mean or 0), float((high or temp_mean or 0) - (low or temp_mean or 0)),
```

number 已将不可用值转成 None。high 或 low 为 0 时，or 又将合法的零替换成均温。用 30 行常数历史调用 build_feature，温度三元组（低、高、均）取 (0,10,5)、(-10,0,-5)、(1,11,6)，返回第 18 个特征分别为 5、5、10，正确值均为 10。训练 L1614 与预测 L3414 共用该函数。

建议写法

```python
mean = temp_mean if temp_mean is not None else 0.0
day_high = high if high is not None else mean
day_low = low if low is not None else mean
temp_range = day_high - day_low
```

**验证和取舍**　不改变特征顺序，也不要顺手把缺测湿度改成 0。扩展 tests/test_forecast_system.py L81、474，覆盖零度、缺一端、均温空值。冻结旧模型做新旧特征对照，再决定是否需要版本化或重训。

### A04　没有重叠目标日也能得到“一致”

**结论缺陷 · 先处理 · 高**

`forecast_system.py` L5604–5607 · `compare_release_to_base`

```python
for release in release_rows:
    base = base_by_date.get(str(release["date"]))
    if not base:
        continue
```

`forecast_system.py` L5656–5658 · `compare_release_to_base`

```python
else:
    revision_level = "none"
    recommendation = "校验结论：与昨晚17时预测一致，无需处理。"
```

`forecast_system.py` L5727–5731 · `release_revision_recommendation`

```python
def release_revision_recommendation(comparison: dict) -> str:
    recommendation = str(comparison.get("recommendation") or "")
    if recommendation.startswith("校核结论："):
        return recommendation
    changes = comparison.get("changes") or []
```

run_daily_release L6385、6452 仅有非空基准仍不足以确认目标日重合。输入各一条不同日期的记录，changes 为空，revision_level 为 none，release_revision_recommendation 返回“与昨晚17时预测一致”。同一份输出的逐日明细 L5724 又说未找到可比较记录。另有“校核结论”和“校验结论”两套前缀，导致正常生成的文案被重新推断。

建议写法

```python
if not changes:
    return {"changes": [], "revision_level": "unavailable",
            "weather_changed": False, "material_change_reasons": [],
            "recommendation": "目标日没有重合，无法比较，请核对预测期次。"}
```

**验证和取舍**　展示端优先读取结构化状态，在兼容旧数据时才推导文案。用 0、1、3 个配对日及重复日分别验证，部分重合要显示配对数。保留次日上午不覆盖前晚简报的约束。

### A05　年度 Excel 导入会把未覆盖的历史值当作撤销

**数据保留风险 · 先处理 · 高**

`chart_runtime/ledger_export_runtime/import_city_daily_manual_overrides.mjs` L105–113

```js
const city = String(row[column["城市"]] ?? "").trim();
const day = toIsoDate(row[column["日期"]]);
if (!city || !day || !ledger.records?.[city]?.[day]) continue;
const note = String(row[column[noteHeader]] ?? "").trim();
for (const [pollutant, header] of pollutantColumns) {
  const entered = toNumber(row[column[header]]);
  const sourceValue = defaultValue(city, day, pollutant);
  if (entered === null || sourceValue === null) continue;
  if (Math.abs(entered - sourceValue) <= 1e-9) continue;
```

`chart_runtime/ledger_export_runtime/import_city_daily_manual_overrides.mjs` L127–135

```js
const currentMap = new Map(
  overrides.map((item) => [`${item.city}|${item.date}|${item.pollutant}`, item]),
);
const changeHistory = [...(previous.change_history ?? [])];
const allKeys = new Set([...previousMap.keys(), ...currentMap.keys()]);
for (const key of allKeys) {
  const before = previousMap.get(key);
  const after = currentMap.get(key);
  const beforeValue = before?.confirmed_value ?? null;
```

年度工作簿按年，data_paths.py L11 的覆盖 JSON 跨年共用。导入器只收集本表差异，之后遍历新旧键的并集并用新数组整体替换（L145–162）。用 Node 执行 L24–75、82–158，预置 2025 和 2026 各一条 PM2.5 覆盖，输入仅含 2026 一行且有效值为 bad。输出 overrides 为空，两年均记为恢复默认。未出现、格式错误、明确恢复在这里合流。

建议写法

```js
const updated = new Map(previousMap);
// 仅处理本次有效、唯一、可核对的键
if (entered === null || sourceValue === null) throw new Error("请核对有效值和来源");
if (Math.abs(entered - sourceValue) <= 1e-9) updated.delete(key);
else updated.set(key, override);
```

**验证和取舍**　只在存在原覆盖或确有人工输入的字段上处理异常，允许原本就空的测项。整表校验成功后才替换，未出现的键保留。空白是否表示撤销须明确。用两年、多行重复键、非法值和显式恢复做往返测试。tests/test_daily_local_reuse.py L1517 当前使用年度样本。

### A06　文字回顾、五图和七图对人工值的解释有分歧

**业务契约 · 先核实 · 路径高，规则待定**

`generate_briefing.py` L1174–1178 · `run`

```python
applied_corrections = apply_manual_corrections(
    ledger_daily,
    corrections_path=DAILY_QC_CORRECTIONS_PATH,
    target_date=end_date,
)
```

`generate_daily_charts.py` L2857–2861 · `build_payload_from_prepared_daily_data`

```python
applied_excel_overrides = apply_excel_manual_overrides(
    daily,
    overrides_path=CITY_DAILY_MANUAL_OVERRIDES_PATH,
    target_date=target_date,
)
```

文字回顾在 L1181 转回 Observation，L1211 导出年度表，L1247–1261 还可能合并审核基线。未见它先导入年度编辑或应用 Excel 覆盖。五图 L3005 先导入，再按固定修正、Excel 的次序应用。七图 L1512–1525 也按此顺序。导入器 L153 明写人工值进入文字简报。单独执行文字回顾时，年度表导出器从 JSON 重建文件，存在覆盖尚未导入的用户编辑的风险。

建议写法

```python
# 先确认业务优先级，再由同一入口产生有效值和修改证据
effective, audit = prepare_city_values(source, corrections, overrides, period)
records = ledger_daily_to_city_records(effective)
```

**验证和取舍**　构造平台值 40、固定修正 38、Excel 值 35，分别检查文字、两类图及导出表。再加审核基线 37，确认谁优先。若业务允许不同，应写明并同步导入器说明。不要直接合并两份修正函数，五图 L520–543 还保留修正状态细分。

**补充静态判断**　`generate_daily_charts.py` #433 L2853–2857 先应用 JSON 修正再应用 Excel 人工层。对照 L2974、3553 的来源说明时，先分清“原始数据来自哪里”和“最终展示的是哪一层”。建议合成同一日两次覆盖，同时核对图值、导出值、来源标注与修改记录，避免仅凭固定标签推断计算使用了原值。

### A07　平台互斥不能防止城市台账的旧快照覆盖新值

**并发风险 · 先处理 · 高**

`generate_briefing.py` L1055–1059 · `run`

```python
reviewed_period, raw_period = current_year_source_periods(
    end_date, policy_date=end_date + timedelta(days=1)
)
ledger = load_ledger(CITY_DAILY_LEDGER_PATH)
ledger_updates: list[dict[str, object]] = []
```

`generate_daily_charts.py` L3106–3109 · `build_live_payload`

```python
ledger = load_ledger(CITY_DAILY_LEDGER_PATH)
ledger_updates: list[dict[str, object]] = []
print(f"  3/6 下载{target_date}城市日均原始数据并写入台账……")
raw_path, national_stations = download_city_daily_data(
```

`city_daily_ledger.py` L55–59 · `save_ledger`

```python
temporary = path.with_suffix(path.suffix + f".{os.getpid()}.tmp")
temporary.write_text(
    json.dumps(ledger, ensure_ascii=False, indent=2), encoding="utf-8"
)
temporary.replace(path)
```

下载中心 L151–179 和主菜单 L751–792 启动独立任务。文字 L1141、五图 L3192、七图 L1410–1441 保存同一个 CITY_DAILY_LEDGER_PATH。下载锁只包围平台操作，Excel 排他锁在 city_daily_ledger.py L468 以后。临时文件保证每次替换完整，却不保证两个写入都生效。临时目录实验中，两个读者先读空表，各合并同城同日 raw 和 reviewed，依次保存，重读只剩 reviewed。文字转换 L734–743 对 O₃ 的保护也只看到旧快照。

建议写法

```python
# 下载、解析留在锁外。所有写入入口采用同一跨进程锁。
with ledger_write_lock(path):
    latest = load_ledger(path)
    apply_changes(latest, incoming)
    save_ledger(path, latest)
```

**验证和取舍**　传入增量，已有 O₃ 和月审状态在锁内重读后合并。避免持锁等待浏览器。若单个协调进程已能统一写入，优先单写者。用同步屏障重放两种保存顺序，验证两层、历史和月审标记。tests/test_platform_download_scheduling.py L133–166 只证明模拟子进程的平台并发上限。

### A08　缓存校验失败后，重新下载也可能没有修复缓存

**恢复逻辑 · 先处理 · 高**

`official_report_cache.py` L94–101 · `register_official_report`

```python
_validate_official_file(source_path, validator)
digest = file_sha256(source_path)
category_dir = cache_root.resolve() / category
category_dir.mkdir(parents=True, exist_ok=True)
cached_path = category_dir / f"{digest[:16]}_{source_path.name}"
if not cached_path.is_file():
    shutil.copy2(source_path, cached_path)

```

`official_report_cache.py` L146–151 · `_cached_entry`

```python
cached_path = Path(str(entry.get("cached_file", "")))
try:
    _validate_official_file(cached_path, validator)
except _CACHE_VALIDATION_ERRORS:
    return None
return entry
```

acquire_official_report L283–295 重新下载并注册。文件名取源内容摘要前缀和文件名。若旧缓存被截断，而源文件重下后内容和名字均不变，is_file 仍为真。用签名加 fresh 的临时字节和自定义验证器首次注册，改坏缓存为 bad，再次注册同一有效源，缓存仍为 bad。手工入口 L236 还会把索引指向的旧副本拷出。

建议写法

```python
if not cached_path.is_file() or file_sha256(cached_path) != digest:
    copy_verify_and_replace(source_path, cached_path, digest)
```

**验证和取舍**　只在注册时核对目标，不必每个查询都重复读整本。使用同目录唯一临时文件，校验成功后替换，防止源与目标同路径。补“损坏→重下→断网复用”三步测试，现有 tests/test_daily_local_reuse.py L1705 覆盖校验器异常回退。

### A09　小时记录完整与能够追溯来源是两件事

**接口边界 · 近期 · 高**

`station_hourly_ledger.py` L717–723 · `hourly_window_status`

```python
record = station_records.get(observation_time.isoformat())
if record is None:
    missing.append(
        {"station": station, "time": observation_time.isoformat()}
    )
elif record.get("latest_source_export"):
    export_ids.add(str(record["latest_source_export"]))
```

`station_hourly_ledger.py` L734–738 · `hourly_window_status`

```python
record_complete = not missing
return {
    "complete": record_complete and (
        not require_source_files or not missing_source_exports
    ),
```

构造一站 31 个已存在但无 latest_source_export 的记录，只调用 hourly_window_status，默认 strict 路径的 complete 仍为 True。L970 因此走复用，L925 才可能因无文件报错。反方向上，L810、L827、L758 对离线同一窗口反复检查。在线源文件缺失时 L767 还能显示“缺少0条记录”。

建议写法

```python
if record is None:
    missing.append(key)
elif export_id := record.get("latest_source_export"):
    export_ids.add(str(export_id))
else:
    unlinked.append(key)
```

**验证和取舍**　分别返回缺记录、无来源编号、来源文件缺失。离线只要求记录，在线若允许整窗替代文件，要核实文件与当前记录版本一致。保留对外入口校验，内部让已验窗口直接生成 payload。覆盖 tests/test_daily_local_reuse.py L960、988 的两类窗口，不把旧台账一律判坏。

### A10　导出的来源列可能写成另一种来源

**可追溯性 · 近期 · 高**

`chart_runtime/ledger_export_runtime/export_city_daily_ledger.mjs` L50–53

```js
const monthRecord = ledger.monthly_review_records?.[day.slice(0, 7)];
const sourceKind = monthRecord?.status === "completed" ? "reviewed" : "raw";
const source = days[day][sourceKind] ?? days[day].raw ?? days[day].reviewed;
if (!source) continue;
```

`chart_runtime/ledger_export_runtime/export_city_daily_ledger.mjs` L70–74

```js
mainRows.push([
  city,
  day,
  sourceKind === "reviewed" ? "审核" : "原始",
  values.pm25 ?? null,
```

月度状态选出期望来源，取不到时退到另一层，但写入来源列仍使用原先的 sourceKind。已完成月审但仅有 raw 的行会标“审核”，反向亦然。导入脚本 L68–74 采用类似回退。

建议写法

```js
const preferred = reviewed ? "reviewed" : "raw";
const actual = versions[preferred] ? preferred : versions.raw ? "raw" : "reviewed";
const source = versions[actual];
if (!source) continue;
```

**验证和取舍**　来源列使用 actual，必要时另写“预期审核，实际原始”。以两层齐全、各缺一层、两层全空验证。此处只针对年度浏览视图，不给严格 materialize 增加静默降级。

### A11　Excel 列查找可以简化，但匹配顺序要另审

**逻辑简化 · 近期 · 高**

`generate_daily_charts.py` L421–428 · `_column_index`

```python
matches = [
    index
    for index, header in enumerate(headers)
    if any(key == header or key in header for key in keys)
]
if not matches:
    raise DailyChartError(f"Excel 中找不到字段：{'/'.join(keys)}。")
return matches[0]
```

`generate_weekly_charts.py` L492–495 · `parse_station_daily`

```python
header_index, headers = _find_header_row(matrix, ("站点", "日期", "PM2.5"))
station_index = _column_index(headers, ("站点", "站点名称"))
date_index = _column_index(headers, ("日期", "数据时间"))
pm25_index = _column_index(headers, ("PM2.5",))
```

字符串相等已包含在 in 内，且只用首项。小时台账 L245–253 和官方校验 L60–64 有同一判断。输入 O3_8H、O3，查 O3 返回 0，说明当前没有精确优先。另一个独立问题是周报先要求“日期”来识别表头，后面才允许“数据时间”，只有后者的表会提前失败。

建议写法

```python
for index, header in enumerate(headers):
    if any(key in header for key in keys):
        return index
raise DailyChartError(f"Excel 中找不到字段：{'/'.join(keys)}。")
```

**验证和取舍**　这段只保持现有首个包含规则。另加交换两列、只有“数据时间”、同时有站点类型和站点名的样例，再决定是否用精确优先及字段别名。否则看似无害的去重会改变业务选择。

### A12　同一条带标噪声值经过不同入口可能改变状态

**跨模块语义 · 先核实 · 高**

`noise_briefing/noise_download.py` L680–686 · `level_and_status`

```python
def level_and_status(name: str, limit: float) -> tuple[Any, str]:
    raw = value_at(row, name)
    try:
        level = float(raw)
    except (TypeError, ValueError):
        return raw, "—"
    return level, "达标" if level <= limit else "不达标"
```

`generate_weekly_charts.py` L999–1002 · `parse_noise_query_rows`

```python
# 49(R)、55(R) 等平台标记仍然是有效监测值，不能因 float 转换
# 失败而从达标率中悄悄排除。
record["Ln(dB)"] = parse_flagged_number(record["Ln(dB)"])
record["source"] = source
```

备用查询将 56(R) 交给 float，失败后状态为破折号。周报显式保留这类数值。build_july_august_cross_table.mjs L484–515 在状态为破折号时优先判无效。如果相同测项经两条路径生成，结论可能不同。不要把空气小时热图 L308–314 明确排除带标值的规则搬到噪声。

建议写法

```python
level, marker = parse_noise_level(raw)
if level is None or marker not in allowed_markers:
    return raw, "—"
return level, "达标" if level <= limit else "不达标"
```

**验证和取舍**　按报表与标记确认可用集合，原始值留证。把 tests/test_noise_pipeline.py L795 的 51 扩展成 51(R)、空、非数和未知标记，与周报测试 L1358 对照。周报日历分母和日报有效数分母本就不同，不应强制统一。

### A13　配对评价不能让两个空编号相认

**指标风险 · 近期 · 高**

`forecast_backtest.py` L422–425 · `release_improvement_summaries`

```python
base_by_key = {
    (str(row.get("预测批次ID") or ""), str(row.get("目标日") or "")): row
    for row in rows if row.get("预测类型") == "evening_base"
}
```

`forecast_backtest.py` L430–434 · `release_improvement_summaries`

```python
base = base_by_key.get((
    str(release.get("来源预测批次ID") or ""), str(release.get("目标日") or "")
))
if not base:
    continue
```

published_forecast_comparison L414–416 对缺失 ID 填空串。用同目标日的 evening_base 和 daily_release，均缺关联编号，PM2.5 误差分别为 5 和 1，仍得到样本 1、改善 4。相同基准键重复时字典还会保留最后一条。新台账 L855 通常有 ID，风险集中在不完整导入。

建议写法

```python
source_id = str(release.get("来源预测批次ID") or "").strip()
target = str(release.get("目标日") or "").strip()
if not source_id or not target:
    unmatched += 1
    continue
base = base_by_key.get((source_id, target))
```

**验证和取舍**　建索引同样拒绝空键，重复键列为冲突。保持普通 MAE 样本与配对样本独立，tests/test_forecast_backtest.py L48 加空 ID、重复 ID、同日不同期次和缺单项误差。

### A14　缺天气码不能等同晴天，缺风向不能等同北风

**缺测语义 · 近期 · 高**

`forecast_backtest.py` L93–96 · `wmo_condition`

```python
def wmo_condition(code: object, precipitation: object = None) -> str:
    value = int(_number(code) or 0)
    if value == 0:
        return "晴"
```

`forecast_backtest.py` L118–121 · `wind_direction`

```python
def wind_direction(value: object) -> str:
    degrees = (_number(value) or 0.0) % 360
    names = ("北", "东北", "东", "东南", "南", "西南", "西", "西北")
    return names[int((degrees + 22.5) // 45) % 8]
```

历史接口 L255–268 将天气码和风向传入这两个函数。分别调用 wmo_condition(None, 12)、wind_direction(None) 得到“晴”“北”。真实 0 也映射到这两个词。缺测混入有效类别后难以追溯。

建议写法

```python
value = _number(code)
if value is None:
    return "未知"
if value == 0:
    return "晴"
```

**验证和取舍**　风向要沿调用链确认未知如何数值化。仅改显示字符串不够，forecast_system.py L1548 仍可能把空角度当 0。可在回测入口跳过缺必要气象字段的样本并报告数量。覆盖 0、空、NaN 和正常方位。

### A15　历史天气回放的分组按模型变化，说明文字仍写死日期

**分析脚本 · 按需 · 高**

`forecast_2345_replay.py` L114–120 · `summarize`

```python
selected = [row for row in rows if row["区间性质"] == kind]
result = {"区间": kind, "样本数": len(selected)}
for label in ("PM2.5", "O3", "AQI"):
    errors = [float(row[f"{label}误差(预测-真实)"]) for row in selected]
    hits = [row[f"{label}区间命中"] == "是" for row in selected]
    result.update({
        f"{label}平均绝对误差": round(fmean(abs(value) for value in errors), 2),
```

`forecast_2345_replay.py` L179 · `main`

```python
"当前模型训练数据截至2026-07-14；7月1日至14日属于训练期内，只能参考，7月15日至8月5日才是样本外结果。",
```

L63、84 读取模型实际训练截止日，L172–175 固定请求两组。对空组调用 summarize 已得 StatisticsError。重训后样本可能全部进入训练期，且报告仍写 7 月 14 日。

建议写法

```python
if not selected:
    return {"区间": kind, "样本数": 0, "状态": "无样本"}
```

**验证和取舍**　同时修改 L198–204 的必填键读取与工作簿展示。说明文字从 training_period 取值。用只有训练期、只有样本外以及两组都有的输入验证。若只保留为一次性研究，固定模型版本并标明日期范围即可。

### A16　让参数说明真实用途，删除无效的承诺

**命名与接口 · 近期 · 高**

`forecast_system.py` L254–259 · `estimate_daily_solar`

```python
def estimate_daily_solar(
    day: date,
    cloud_cover: float,
    precipitation_probability: float = 0.0,
    humidity_mean: float | None = None,
) -> float:
```

`generate_weekly_charts.py` L714–719 · `city_week_payload`

```python
def city_week_payload(
    daily: dict[str, dict[date, dict[str, float | None]]],
    week_start: date,
    cutoff: date,
) -> tuple[list[dict[str, Any]], list[dict[str, Any]]]:
    dates = [week_start + timedelta(days=index) for index in range(7)]
```

`forecast_system.py` L3465–3469 · `build_evening_same_day_proxy`

```python
def build_evening_same_day_proxy(run_day: date, partial: dict) -> dict:
    pm25 = number(partial.get("pm25_partial_mean"))
    o3 = number(partial.get("o3_partial_max_8h"))
    if pm25 is None or o3 is None:
        raise ForecastError("17时临近数据缺少PM2.5或O3临时值。")
```

辐射估算只直接使用日期、云量，降水概率与湿度已在上游估算云量。城市周统计用开始日加七天，cutoff 不起作用。上午更新 L3504 调用 evening 函数，成功后覆盖状态，缺数据却会报“17时”。这三处使读者误以为还有另一套计算。

建议写法

```python
solar = estimate_daily_solar(self.day, self.estimated_cloud_cover)
proxy = build_same_day_proxy(run_day, partial)
# 调用方按本次时段补充上下文和提示
```

**验证和取舍**　tests/test_forecast_system.py L77–78 仍用四参调用，先核对外部调用。周统计若确实规定七天，可删 cutoff 或校验它等于 week_start + 6 天。generate_weekly_charts.py L1911 的 destination 属于下载回调接口，应保留并改为 _destination，勿自动删所有未用形参。

**补充静态判断**　`forecast_system.py` L6755、6762、6768、6782 的四个入口接受禁用建议参数。L5084、5186 在预览和初设读取，晚间 L5397、5409 仍直接调用预览和建议生成。应逐入口说明开关管哪一步；若某入口不支持，应在解析时说明。`briefing_launcher.py` #17 L338–355 重新生成整份设置也可能重置原有选项。用替代调用计数和临时自定义设置验证开关、重新配置与首次初始化，具体应保留哪些字段需确认。

### A17　同一任务的返回码只解释一次

**职责简化 · 近期 · 高**

`briefing_launcher.py` L673–681 · `_execute_suite_task`

```python
print(f"\n[{index}/{total}] {label}")
try:
    code, output_dir = runner()
except Exception as exc:
    result = SuiteTaskResult(
        label,
        1,
        creates_graphs=creates_graphs,
        reason=f"{type(exc).__name__}: {exc}",
```

`briefing_launcher.py` L708–715 · `_collect_suite_task`

```python
"""Execute one suite task without adding another numbered console section."""
try:
    code, output_dir = runner()
except Exception as exc:
    return SuiteTaskResult(
        label,
        1,
        creates_graphs=creates_graphs,
```

_execute_suite_task 和 _collect_suite_task 都跑 runner、把异常改写为 SuiteTaskResult、格式化失败原因。并行任务 L784 和串行补做 L816 已使用后者，周图 L830 仍走前者。保留编号输出，复用现有执行逻辑即可。

建议写法

```python
print(f"\n[{index}/{total}] {label}")
result = _collect_suite_task(label, runner, creates_graphs=creates_graphs)
# 接续现有成功、失败和目录提示
return result
```

**验证和取舍**　以成功、非零退出、有目录的失败和抛异常分别对照，验证 runner 只调用一次。保留 returncode=None 表示跳过。下载中心首轮后台日志与前台交互有真实差别，不强求共用一个执行器。

### A18　删掉重复默认值，但保留历史兼容

**局部简化 · 近期 · 高**

`station_hourly_ledger.py` L411 · `apply_manual_quality_actions`

```python
note = str(item.get("manual_note", "") or "").strip()
```

`station_hourly_ledger.py` L351–352 · `effective_hourly_value`

```python
raw_numeric = cell.get("raw_numeric", cell.get("heatmap_value"))
return _plain_number(raw_numeric)
```

导入 manual_note 时 get 的空串默认和后面的 or 重叠。L415、575 同类。相邻的 raw_numeric 从旧字段回退却有真实含义，键存在且为 None 与缺键的行为不同。

建议写法

```python
note = str(item.get("manual_note") or "").strip()
raw_numeric = cell.get("raw_numeric", cell.get("heatmap_value"))
```

**验证和取舍**　测空键、None、空白和正常备注。显式 raw_numeric=None、heatmap_value=8 必须保持无效。不要全局替换 get 或把所有键改成下标。

### A19　平台导出先识别格式，再选择读法

**读写边界 · 近期 · 高**

`official_report_cache.py` L28–32 · `is_official_xls`

```python
def is_official_xls(path: Path) -> bool:
    try:
        return path.is_file() and path.read_bytes()[:8] == OFFICIAL_XLS_SIGNATURE
    except OSError:
        return False
```

`generate_weekly_charts.py` L201–204 · `_reuse_previous_file`

```python
candidate = previous_run / "原始数据" / filename
if not _valid_cached_download(candidate):
    continue
if not accepted(candidate):
```

`noise_briefing/noise_download.py` L510–512 · `read_export_matrix`

```python
signature = path.read_bytes()[:8]
if signature == bytes.fromhex("D0CF11E0A1B11AE1"):
    workbook = xlrd.open_workbook(path, on_demand=True)
```

只读文件头却把整份文件装进内存。周图 L175–182 的 accepted 再次调用 _valid_cached_download，它在 L152 也整文件读取。简报 L660–678、786–801 的按需资源只在正常路径释放，重复县区异常可绕过释放。

建议写法

```python
with path.open("rb") as stream:
    signature = stream.read(8)
# xlrd 工作簿成功打开后，读取逻辑用 try/finally 释放。
```

**验证和取舍**　二进制签名读取可共用。JSON 仍需完整解析。若去掉前一次检查要保留“格式失败”和“内容失败”两类提示。对缺文件、假后缀、短文件、重复县区、解析抛错验证。

### A20　下载失败后，复制了一部分不代表已经恢复

**回退边界 · 先处理 · 高**

`noise_briefing/noise_menu.py` L503–513 · `run_download_and_prepare`

```python
        target = archive / source.name
        try:
            shutil.copy2(source, target)
        except OSError:
            continue
        else:
            copied.append(target)
if not copied:
    print(f"已保留本次运行文件夹，便于排查或稍后重试：{archive}")
    return code or 3
print("\n省噪声平台本次查询暂时失败，已复用同一汇报日的完整原始数据：")
```

latest_complete_archive L524–548 检查源目录的必需文件组。复制时任一文件失败就 continue，只要复制了一份就报告完整复用并进入 prepare_status_records。部分本次输出还可能与旧文件共存。L485 已限定 code 非零，两个 return code or 3 也能直接写 return code。

建议写法

```python
for source in required_files:
    shutil.copy2(source, staging / source.name)
validate_archive(staging, report_date)
return prepare_status_records(report_date, staging)
```

**验证和取舍**　先在独立目录集齐并校验，再发布到本次目录。保留失败材料并报告具体文件。tests/test_noise_pipeline.py L360、376、502 补第二份复制失败、年初审核段可缺、失败目录恰好排在首位。

### A21　旧工作簿可少一张表，已存在的表解析失败应可见

**人工记录风险 · 近期 · 中高**

`chart_runtime/noise_calendar_builder/build_july_august_cross_table.mjs` L1487–1489

```js
} catch {
  // 兼容首次生成以及没有历史存档表的旧版工作簿。
}
```

`chart_runtime/noise_calendar_builder/build_july_august_cross_table.mjs` L2355–2360

```js
const fullYearLedgerOutput = await SpreadsheetFile.exportXlsx(fullYearLedger.workbook);
const ledgerOutput = await SpreadsheetFile.exportXlsx(sourceLedgerWorkbook);
await fullYearLedgerOutput.save(fullYearLedgerPath);
await ledgerOutput.save(sourceLedgerPath);
const output = await SpreadsheetFile.exportXlsx(workbook);
await output.save(workbookPath);
```

loadStationSourceLedger L1476–1539 把取表、读值、按列解释包在同一 catch。读取异常和旧版缺表都可继续。main L2191 读入，L2357–2364 先保存多份正式文件再回读，后续验证失败时部分文件可能已更新。

建议写法

```js
const sheet = findOptionalSheet(previous, "人工记录存档");
if (sheet) readHistoryRows(sheet, result);
// 只把明确缺表视为兼容情形，其他读取错误向上报告。
```

**验证和取舍**　用旧版本缺表、新版损坏、第二本保存失败分别验证。优先在临时目录回读验收后再替换，并保留可恢复的上一版。多文件逐一替换仍非整体原子事务。

### A22　按内容相似删除重复文件需要更严格的依据

**归档风险 · 先核实 · 高**

`organize_daily_archives.py` L110–116 · `files_equal`

```python
def files_equal(self, source: Path, target: Path) -> bool:
    if (
        source.stat().st_size == target.stat().st_size
        and sha256(source) == sha256(target)
    ):
        return True
    return legacy_excel_values_equal(source, target)
```

`organize_daily_archives.py` L122–125 · `remove_identical_duplicate`

```python
self.record(f"删除同内容重复件：{source}（保留 {target}）")
if self.apply:
    source.unlink()
self.stats["duplicates_removed"] += 1
```

legacy_excel_values_equal L48–82 对比表名、尺寸、单元格类型和值。公式缓存、格式及其他非值信息可能不同。该判定最终授权 apply 下删除源文件。对官方留证件，字节相同与数据等价应分开表达。

建议写法

```python
if same_bytes(source, target):
    remove_duplicate(source)
elif same_cell_values(source, target):
    record_conflict(source, target)
```

**验证和取舍**　若业务只要求数值相同，可保留明确选项。用相同字节、同值不同格式、同值不同公式和读取失败四组副本验证 dry-run 与 apply。打开第二本失败时也应释放第一本。未执行归档操作。

### A23　测试应允许改名，也要能发现流程少跑一步

**测试设计 · 近期 · 高**

`tests/test_noise_pipeline.py` L162–163 · `test_noise_calendar_has_standalone_update_cli`

```python
self.assertIn("refresh_code = update_persistent_noise_records(report_date, input_dir)", menu)
self.assertIn("if refresh_code == LOCKED_WORKBOOK_CODE", menu)
```

`tests/test_forecast_exports.py` L54–56 · `test_control_advice_failure_is_a_manual_review_not_core_forecast_failure`

```python
source = Path(forecast_system.__file__).read_text(encoding="utf-8")
self.assertIn("管控举措第二段属于人工审核材料", source)
self.assertIn("manual_review_required", source)
```

检查代码字符串会把局部变量名固定下来，却不能证明异常分支执行。相邻 tests/test_noise_pipeline.py L170–188 已有更合适的例子，替换外部依赖后检查传参和调用次数。模板明文、用户提示词和无法直接运行的 PowerShell 结构检查仍有独立价值。

建议写法

```python
update.assert_called_once_with(report_date, archive)
self.assertEqual(code, expected_code)
```

**验证和取舍**　只改局部变量名应通过，取消刷新或错误覆盖核心预测状态应失败。保留真实 Excel 端到端验收作为单独层次。

### A24　先写明决定审核范围的是哪一天

**不要机械统一 · 近期 · 高**

`generate_briefing.py` L1055–1057 · `run`

```python
reviewed_period, raw_period = current_year_source_periods(
    end_date, policy_date=end_date + timedelta(days=1)
)
```

`generate_daily_charts.py` L3017–3020 · `build_live_payload`

```python
decision_date = policy_date or (target_date + timedelta(days=1))
reviewed_end, raw_start = current_year_daily_periods(
    target_date, policy_date=decision_date
)
```

`generate_weekly_charts.py` L1724–1726 · `download_payload`

```python
calendar_reviewed, calendar_raw = split_reviewed_and_raw_periods(
    calendar_start, cutoff
)
```

简报按统计日次日，五图可传汇报日，七图按已结束星期日。合成调用统计日 2026-08-09、决策日 08-10，简报审核到 07-31，单按截止日计算则到 06-30。L817 的简报函数还写死 9。日图、简报两处同月条件接近；跨月分支和周报窗口另有含义。

建议写法

```python
reviewed, raw = split_periods(start, cutoff, policy_date=report_date)
# 周报在业务确认按截止日判断后，显式传 policy_date=cutoff
```

**验证和取舍**　先补真实调用的双日期测试。覆盖 8 月 9 日报 10 日、月末报次月 1 日、跨年、周日当天和周一。保留两个有语义的日期。这里只建议共享纯分段规则，不能直接拿现有双参函数替换三处。

### A25　真正重复的是读取动作，不是所有 Excel 业务规则

**去重 · 近期 · 高**

`daily_official_validators.py` L39–45 · `_read_xls_matrix`

```python
def _read_xls_matrix(path: Path) -> list[list[object]]:
    workbook = xlrd.open_workbook(path, on_demand=True)
    try:
        sheet = workbook.sheet_by_index(0)
        return [sheet.row_values(index) for index in range(sheet.nrows)]
    finally:
        workbook.release_resources()
```

`station_hourly_ledger.py` L256–263 · `_parse_hour`

```python
def _parse_hour(value: object) -> datetime | None:
    parts = [int(item) for item in re.findall(r"\d+", str(value or ""))]
    if len(parts) < 4:
        return None
    try:
        return datetime(parts[0], parts[1], parts[2], parts[3])
    except ValueError:
        return None
```

与 generate_daily_charts.py L317、station_hourly_ledger.py L227 的首表读取一致。小时解析也与另外两处 L1026、daily_official_validators.py L67 一致。相反，表头规范化对全角符号、PM₁₀ 和空白的处理并不完全相同。周报 L44–51 从日报导入私有函数，使维护周表的人还要理解日报异常。

建议写法

```python
matrix = read_first_xls_sheet(path)
headers = find_station_headers(matrix)
# 调用层负责日期范围、站点覆盖、带标值语义与错误提示
```

**验证和取舍**　提取无业务依赖的读取与小时解析，留意原测试 patch 的位置。Node 路径查找也重复于城市 L352、448，五图 L2430，站日 L189，站时 L79，噪声菜单 L149，共五个文件六处。统一查找顺序即可，找不到时各模块保留自身异常。验证从子目录直接启动的导入路径。

### A26　未被主流程使用的实现先辨别去向

**阅读障碍 · 按需 · 中高**

`generate_daily_charts.py` L2584–2586 · `_direct_template_output`

```python
def _direct_template_output(payload_path: Path, output_dir: Path) -> Path:
    """复制原始模板，只修改第一张表的结果单元格，保留其余 OOXML 对象。"""
    payload = json.loads(payload_path.read_text(encoding="utf-8"))
```

`generate_daily_charts.py` L2724–2726 · `_direct_template_output`

```python
patch_hourly()
patch_ranking("xl/worksheets/sheet8.xml", "PM2.5", 3, "B16", 24)
patch_ranking("xl/worksheets/sheet12.xml", "O3", 5, "B18", 28)
```

`login_portal.py` L571–576 · `login_error_is_present`

```python
def login_error_is_present(page: Page) -> bool:
    marker = page.locator("#errorMsg")
    if marker.count() != 1:
        return False
    text = (marker.text_content() or "").strip()
    return bool(text)
```

_direct_template_output 的说明及 L2731 日志声称只改第一张表，实际还处理小时与两张排名表。L3623–3636 当前两条出图路径都未调用它。login_error_is_present 与 L579 的文本查询重复，L674 用后者。仓内文本检索均未见这两个函数的其他引用。

建议写法

```python
error_text = login_error_text(page)
if error_text:
    handle_login_error(error_text)
```

**验证和取舍**　核查外部调试入口和既有样例，再决定移出主模块或清理。区分 tests/test_daily_charts.py 仍直接验证的 apply_pollution_days 等函数。不能用无静态引用作为删除授权。

**补充静态判断**　`generate_daily_charts.py` #428 L2713、2716 的 `chr(81 + i)` 在第 11 列得到 `[`，按 Excel 列号应为 AA。基准脚本中 `_direct_template_output` 只有定义，不能认定日常五图已受影响。若确认保留该路径，可用明确列序列 Q 至 AA 或现成列名转换函数，并检查第 10、11 名的辅助单元格。

### A27　日历生成器的名字把读者引向旧脚本

**可维护性 · 近期 · 高**

`chart_runtime/noise_calendar_builder/build_july_august_cross_table.mjs` L46–50

```js
function configurePeriod(reportDate) {
  const cutoff = addDays(parseIsoDate(reportDate), -1);
  PERIOD_YEAR = cutoff.getFullYear();
  RANGE_START = `${PERIOD_YEAR}-01-01`;
  RANGE_END = `${PERIOD_YEAR}-12-31`;
```

`chart_runtime/noise_calendar_builder/build_july_august_cross_table.mjs` L2173–2178

```js
async function main() {
  const args = parseArgs(process.argv.slice(2));
  const reportDate = String(args["report-date"] || isoDate(new Date()));
  configurePeriod(reportDate);
  const cutoff = isoDate(addDays(parseIsoDate(reportDate), -1));

```

noise_briefing/noise_menu.py L27–30、417–425 指向 build_july_august_cross_table.mjs，实际已按汇报日计算全年，反倒是 noise_calendar_builder.mjs L4、14–15、34 在使用固定目录和 2026 年样例。另有几份检查脚本写死旧工程目录。

建议写法

```python
NOISE_CALENDAR_BUILDER = CHART_RUNTIME / "noise_calendar_builder" / "build_noise_calendar.mjs"
```

**验证和取舍**　迁移前搜索脚本名引用，更新基于路径的测试，保留必要的旧命令入口。样例脚本标明年份和只读输入，避免针对错误目录操作。Git 清单内共 249 个 BEGINNER-GUIDE 标记，优先清理“关键输入为空”或重复读法，保留解释 Excel 值转换等真实限制的注释。

### A28　不要让菜单猜测是哪一个子进程生成了目录

**并发与命名 · 按需 · 中高**

`briefing_launcher.py` L570–572 · `_newest_new_run`

```python
after = _run_directories(root, report_date)
created = sorted(after - before, reverse=True)
return created[0] if created else None
```

`generate_daily_charts.py` L2410–2416 · `new_run_directory`

```python
stamp = datetime.now(SHANGHAI).strftime("%Y%m%d_%H%M%S")
run_dir = day_dir / stamp
suffix = 1
while run_dir.exists():
    suffix += 1
    run_dir = day_dir / f"{stamp}_{suffix}"
run_dir.mkdir(parents=True, exist_ok=False)
```

主菜单对执行前后目录集合求差，再按名称倒序选第一项。若同日从另一个窗口启动，最新目录未必属于本次命令。秒级时间戳加 _2 到 _10 也不保证字典序等于创建顺序。

建议写法

```python
# 由子进程成功后明确报告本次目录
print(f"OUTPUT_DIR={run_dir.resolve()}")
```

**验证和取舍**　优先用已有结果通道或独立清单，保持实时日志及交互。没有并发使用场景时，只需在多候选时提示。测试单候选、无新目录、双候选、退出码失败和中文路径。

## 整体评价与建议顺序

代码最容易读的地方是业务名词和流程一致。例如下载中心 L235–259 将首轮、补做、总结依次展开。首轮结果被复制是为了同时解释失败和重试成功。对这类代码，删掉中间量会损害可读性。相反，脚本间的日期、来源、有效值和默认值一旦隐含在多个字典里，读者很难判断一行代码是否安全。建议每次只确定一条事实由谁解释。

**应该保留的复杂性**

- 原始值、审核值、人工有效值分层。保留 materialize 的深复制、人工修正原值比对和历史留痕。缺一条站日与该条测值无效具有不同意义。
- 空气质控、小时热图和噪声带标值各自的解析语义。保留 24 小时质控与 31 小时窗口，噪声断网与有记录但无有效 Ln 也须区分。
- 登录及下载的同平台互斥、前台交互、跨平台并发和异常清理。平台锁的本地 RLock 与文件锁承担不同范围。后台日志失败时说明“日志操作失败”比一概说“打开失败”更准确。
- 前晚与上午的观测截止、首个预测日和代理值替换规则。forecast_system.py L3411–3459 用未加运行期校正的基础轨迹递推，发布结果单独保存，不能为省变量将两者合并。旧模型特征末尾兼容及缺湿度处理也应保留。
- 允许用户手工确认的环节。噪声状态先生成、声源后确认，周图需要的站点覆盖、产物回读和 Excel 自有进程识别各自有独立失败后果。

**长函数如何处理**

| 入口 | 先抽出的业务问题 | 留在入口的决定 |
|---|---|---|
| generate_weekly_charts.py L1712–2248 | 城市数值来自有效快照、来源快照还是补下载，返回采用路径及依据 | 是否仅允许已有材料、是否继续、组装七图 |
| generate_daily_charts.py L2991–3422 | 一次城市台账更新应写入哪些新值、怎样重读最新版本 | 联网与离线选择。沿用 L2831 的共同计算入口 |
| forecast_system.py L5234–5595、6367–6582 | 哪些输入决定期次，什么条件下有资格比较 | 发布和校核的不同顺序，以及哪些材料需要人工复核 |
| noise_generate.py L805 起 | 给定归档，哪些文件满足本次计算 | 状态刷新还是正式出图，失败时保留哪些材料 |

先画清输入、输出和文件写入点。若拆分后调用者仍需传递大批局部状态，优先保留连续代码段。不要按行数切成一排难以命名的函数。闭包只在环境确属本次任务时保留，例如周图下载回调。数值运算中的 x、y 和权重表达短且惯用，优先改缺乏业务主语的 depths、含义偏窄的 evening 及误导性的脚本名。

**后续路线，仅供确认**

1. 优先复核 A41–A43：用临时副本核对拒绝前后文件内容和模型数值。再核对 A44、A45、A48–A51 及 A02–A08、A20–A22、A35–A36。逐项说明触发输入、预期、实际及是否能到达正式流程。
2. 需要业务判断的规则单独确认：空白是否撤销人工值，文字回顾和审核基线谁优先，噪声带标值与缺测分母，周图切换审核层用截止日还是汇报日，以及旧归档能否刷新已有值、有效快照损坏后能否退回来源层。预测端需明确缺测回退及回测样本边界。
3. 学习上从 A01 看“需要记住多少状态”，工程上可先选择 A17 或 A18 的小范围改动。A11 的等价简化与改变列优先级分两批。每批先给方案，确认后实施，再对照真实源码和测试学习、验收、更新双记录。
4. 有了对照样本再处理 A24–A28。长期任务按业务边界安排，避免一次移动预测、台账和图表代码。源码能读懂、行为有证据、改动理由讲得清，是停止继续拆分的标准。

## 交叉复核清单

| 编号 | 独立复核时应尝试推翻的判断 |
|---|---|
| A01 | 是否存在外部调用者读取具体深度，或不按栈退出的机制 |
| A02、A12 | 实际工作簿在 Python 解析前是否保证站名无空格，哪些标记应参加噪声统计 |
| A03、A14 | 哪些模型版本实际使用温差，天气缺测是否被前置数据拒绝 |
| A04、A13 | 历史导入是否强制唯一的非空期次与完整三日重合 |
| A05、A06 | 覆盖文件是否在外部按年隔离，简报是否明确排除 Excel 人工值 |
| A07 | 是否存在进程外的统一写入者，所有入口是否受其约束 |
| A08、A09 | 缓存命名、重下文件名、旧数据迁移能否排除示例条件 |
| A20–A22 | 缺一件复制材料能否被下游拦截，旧台账是否有备份，归档是否允许只按单元格值认定重复 |
| A35–A40 | 年末及闰日、损坏文件、有效分母、缺路径、未知状态和期次保存后中断，哪些已有上游保护 |
| A41、A42 | 失败时是否另有机制完整保留旧件，下一次运行实际读取哪一版 |
| A43 | 分别只在训练段、留出段缺一天辐射，哪些目标会产生非有限数，在哪一步停止 |
| A44、A45 | 缺项时风向和风速是否仍属于同一小时，页面白天缺值能否由同日备用记录正确补足 |
| A46、A47 | 连续雨天是否真的发生转折，相同区间只经 JSON 往返是否仍报变化 |
| A48、A51 | 历史归档是否有权刷新已有站日，后段清单冲突时哪些值已写入 |
| A49、A50 | 检查与生成是否选中同一层，源表重复能否在转换为字典前被拦下 |
| A52 | 三种回测各自的实际起止和训练期重叠数是多少，哪种评价需要期外样本 |

复核结论建议用“成立、限定场景成立、证据不足、不同意”，同时给出行号和反例。出现不同意见先核对基准及具体数据，再讨论风格。不以两个审查员是否同时发现作为判定依据。

## 附录一　模块覆盖与复核入口

行数按分析副本计算。函数数包括嵌套定义，只对 Python 统计。脚本还包含顶层执行逻辑。

| 文件 | 行数 | 函数 | 审查重点与判断 |
|---|---:|---:|---|
| `START_BRIEFING.bat` | 18 | — | 标准菜单，要求已有解释器，保留退出码 |
| `START_HERE.bat` | 54 | — | 首次启动，兼顾安装和正常启动，不合并环境准备与日常运行 |
| `briefing_launcher.py` | 1035 | 43 | 全套的并发、串行重试、周图门槛和目录归属。A07、17、28 |
| `build_advice_library.py` | 178 | 8 | 分段读文档后按发布日期去重。保留单文件失败记录，同日两个正式件宜留冲突清单 |
| `chart_runtime/build_daily_charts.mjs` | 596 | — | CHART_PAYLOAD 输入的图表构造路线。与实际模板更新入口区分，先查外部调用 |
| `chart_runtime/export_wps_range_picture.ps1` | 27 | — | WPS 包装入口复用 native_chart_export，保持薄层 |
| `chart_runtime/ledger_export_runtime/export_city_daily_ledger.mjs` | 256 | — | 年度视图。核对来源标签、人工覆盖和固定日期调试输出 L254–255。A06、10 |
| `chart_runtime/ledger_export_runtime/export_station_daily_ledger.mjs` | 93 | — | 站日导出只做展示，避免在视图补造缺测值 |
| `chart_runtime/ledger_export_runtime/export_station_hourly_manual_ledger.mjs` | 234 | — | 小时导出显示原始值、动作和行备注，与回读保持往返 |
| `chart_runtime/ledger_export_runtime/import_city_daily_manual_overrides.mjs` | 163 | — | 城市年度回读和历史覆盖。A05 |
| `chart_runtime/ledger_export_runtime/import_station_hourly_manual_ledger.mjs` | 143 | — | 小时回读已检查重复键及操作。保持不修改原始值，另测字符串和日期对象等价 |
| `chart_runtime/ledger_export_runtime/stage2_test_edit_city_ledger.mjs` | 97 | — | 城市工作簿试改夹具，隔离真实台账 |
| `chart_runtime/ledger_export_runtime/stage3_test_edit_station_hourly_ledger.mjs` | 73 | — | 四站宽表试改夹具，保留按主键定位 |
| `chart_runtime/native_chart_export.ps1` | 282 | — | 原生图与范围图片，保留按对象释放及失败清理 |
| `chart_runtime/noise_calendar_builder/analyze_history_merge.mjs` | 107 | — | 历史合并比对，固定旧路径，定位为一次性研究 |
| `chart_runtime/noise_calendar_builder/build_full_year_noise_history_ledger.mjs` | 381 | — | 全年历史台账生成，输入目录和校验样例应参数化 |
| `chart_runtime/noise_calendar_builder/build_july_august_cross_table.mjs` | 2598 | — | 生产周表与日历。人工声源覆盖、持久化和回读验收。A12、21、27 |
| `chart_runtime/noise_calendar_builder/build_noise_rate_audit.mjs` | 384 | — | 达标率核对表，保留独立验证用途，归类为研究脚本 |
| `chart_runtime/noise_calendar_builder/download_noise_rate_samples.py` | 95 | 2 | 专项样本下载，保留平台锁和独立输出 |
| `chart_runtime/noise_calendar_builder/inspect_history_sources.mjs` | 58 | — | 历史样本结构检查，固定目录不可当正式入口 |
| `chart_runtime/noise_calendar_builder/inspect_noise_order.mjs` | 45 | — | 站序诊断，样例检查与正式生成分开 |
| `chart_runtime/noise_calendar_builder/inspect_persistent_noise_ledgers.mjs` | 31 | — | 持久台账检查，更新运行目录参数 |
| `chart_runtime/noise_calendar_builder/inspect_system_noise_rate.mjs` | 160 | — | 站日与年度达标率比对，保留不同分母的可核对性 |
| `chart_runtime/noise_calendar_builder/noise_calendar_builder.mjs` | 1354 | — | 固定年月示范与多版布局，避免误当生产入口。A27 |
| `chart_runtime/noise_calendar_builder/prepare_sync_test_fixture.mjs` | 51 | — | 同步夹具，按列名和日期写入，禁止指向正式工作簿 |
| `chart_runtime/noise_calendar_builder/refresh_noise_session_manual.py` | 41 | 1 | 手工刷新入口，退出码透传，初读遮蔽处已核对结构 |
| `chart_runtime/noise_calendar_builder/verify_daily_source_flow.mjs` | 43 | — | 固定站日的传递验证，只能证明对应样本 |
| `chart_runtime/noise_calendar_builder/verify_noise_order_sync.mjs` | 94 | — | 同步与站序验证，区分站点顺序和主键定位 |
| `chart_runtime/update_excel_native.ps1` | 1389 | — | 每日 COM 更新、计算等待、排名校验和导图。保留计算状态检查 |
| `chart_runtime/update_original_template.mjs` | 525 | — | 五图模板更新的当前 Node 入口，核对环境变量、输出日期和渲染选项 |
| `chart_runtime/update_weekly_excel_native.ps1` | 1522 | — | 七图原生计算与噪声核对 L1231–1248、1431–1449 是第二道校验 |
| `city_daily_ledger.py` | 521 | 16 | 城市源层、月审、人工值及年度表导出。A05–07、10、24 |
| `county_daily_ledger.py` | 74 | 2 | 县区值变更留痕，现有用途简单，不必强制与城市层共用复杂模型 |
| `daily_briefing_lite.py` | 223 | 11 | 精简版由 report_date 推导统计日，文字和图表并行也要防丢更新 |
| `daily_ledger_only.py` | 211 | 4 | 离线收集器汇总多项缺件。保留一次报告全部缺项，写入副作用要注明 |
| `daily_official_validators.py` | 187 | 7 | 全省 24 小时校验、重复记录和站点集合。不能照搬四站 31 小时窗口 |
| `data_paths.py` | 24 | 1 | 集中路径让共享写入可追踪。日、周官方缓存索引各自独立 |
| `download_center.py` | 308 | 12 | 首轮并行、交互、失败重试三段清晰。保留 first_results 副本 |
| `forecast_2345_replay.py` | 213 | 7 | 事后天气回放，训练截止与空组。A15 |
| `forecast_backtest.py` | 657 | 24 | 发布配对与历史天气映射。A13–14 |
| `forecast_system.py` | 6836 | 195 | 期次、特征、模型、验证和文稿。A03–04、16。先分纯计算与文件交接 |
| `generate_briefing.py` | 1308 | 27 | 简报原始层、月审、基线和文字。A06–07、19、24 |
| `generate_daily_charts.py` | 3670 | 78 | 日图数据准备、小时质控、模板与渲染。A11、19、24–26 |
| `generate_weekly_charts.py` | 2603 | 58 | 七图数据来源、补数、快照和统计。A02、11–12、16、24 |
| `login_portal.py` | 785 | 31 | 状态核对与错误文字提取。A26，敏感行不列入证据 |
| `noise_briefing/noise_download.py` | 1047 | 37 | 噪声日报覆盖、备用查询及状态转换。A12 |
| `noise_briefing/noise_generate.py` | 1059 | 27 | 达标与声源、运行归属和产物校验。保留文件完整性及进程归属双检查 |
| `noise_briefing/noise_login.py` | 310 | 11 | 省噪声入口，保持交互取消与会话释放路径 |
| `noise_briefing/noise_menu.py` | 689 | 30 | 菜单、复用、状态同步与导图。A20、27 |
| `noise_briefing/source_noise_download.py` | 417 | 11 | 专项声源计数 L338 并列由输入顺序决定，与 L205 排序不同，待定并列口径 |
| `noise_briefing/source_noise_login.py` | 351 | 13 | 声源会话按上下文管理，避免重复登录，退出清理独立检查 |
| `noise_briefing/update_noise_template.ps1` | 781 | — | 噪声模板全重算与 Excel 生命周期。不要与每日仅等待计算的逻辑机械合并 |
| `official_report_cache.py` | 300 | 12 | 离线精确查询和多级复用。A08、19 |
| `organize_daily_archives.py` | 382 | 23 | 历史归档、冲突和删除。A22 |
| `output_directory.py` | 56 | 2 | 打开目录失败不应否定业务成果。resolve 在 try 前，若承诺不抛错需覆盖路径解析 |
| `platform_access_lock.py` | 182 | 10 | 线程重入、文件互斥和资源清理。A01 |
| `pollutant_source_policy.py` | 36 | 1 | 按截止日拆分。保留不同调用方的日期语义。A24 |
| `run_login.ps1` | 166 | — | 启动参数和退出码透传，敏感行遮蔽 |
| `station_daily_ledger.py` | 247 | 10 | 四站日均按连续缺段补数，保留有记录但数值为空与缺行的区别 |
| `station_hourly_ledger.py` | 1024 | 34 | 人工动作、来源证明、窗口和导出。A09、18、25 |
| `test_bailian_vision.py` | 189 | 5 | 视觉调用诊断脚本，仅核对静态接口和输出。未发起请求 |
| `tests/__init__.py` | 1 | 0 | 测试包标记 |
| `tests/test_briefing.py` | 590 | 30 | 简报基线及审核日。25 个测试方法 |
| `tests/test_daily_charts.py` | 896 | 41 | 小时、质控、排名和渲染。41 个测试方法 |
| `tests/test_daily_local_reuse.py` | 1797 | 58 | 离线复用、人工值、缓存回退。33 个测试方法 |
| `tests/test_data_ledgers.py` | 168 | 6 | 月审和生成器。6 个测试方法 |
| `tests/test_download_center.py` | 264 | 22 | 命令、日志和重试。15 个测试方法 |
| `tests/test_forecast_backtest.py` | 105 | 5 | 配对评价。5 个测试方法 |
| `tests/test_forecast_exports.py` | 441 | 22 | 期次及模板。21 个测试方法 |
| `tests/test_forecast_system.py` | 917 | 50 | 模型、特征和预报。50 个测试方法 |
| `tests/test_helpers.py` | 283 | 28 | 登录边界与辅助函数。16 个测试方法 |
| `tests/test_noise_pipeline.py` | 895 | 46 | 噪声状态、出图和声源。35 个测试方法 |
| `tests/test_organize_daily_archives.py` | 98 | 4 | 归档试运行及冲突。3 个测试方法 |
| `tests/test_output_directory.py` | 56 | 3 | 目录打开。3 个测试方法 |
| `tests/test_platform_access_lock.py` | 203 | 16 | 同线程重入及进程互斥。9 个测试方法 |
| `tests/test_platform_download_scheduling.py` | 170 | 10 | 平台调度。3 个测试方法 |
| `tests/test_station_daily_ledger.py` | 160 | 4 | 站日台账缺段。4 个测试方法 |
| `tests/test_weekly_charts.py` | 1377 | 52 | 周图有效值、站点覆盖及分母。38 个测试方法 |
| `tools/MAINTENANCE.bat` | 105 | — | 环境检查、打包和测试入口，保留错误码 |
| `tools/generate_function_map.py` | 312 | 12 | 函数地图生成器，本轮未执行，独立统计定义 |
