# Batch 3.1-R｜每周七图设计重审

2026-12-13。修改前 `431a4a7`，当前 `main@c2cc171`。以下源码行号默认指当前提交。旧任务书的四条业务决策继续作为约束，本次研究范围和交付格式按最新任务。现场另有两份未跟踪的输入文档，均原样保留。

**建议先把“选择材料”这件事收口，再减少函数之间转交的数据。** A49 目前仍会误报材料齐备。A48 的历史补缺保护和 A51 的整批保存边界已经成立，适合在现有基础上简化。五种材料仍值得分开准备。它们的业务边界真实存在，但 Batch 3 主要把代码搬出了主函数，路径、状态和 16 个组装参数仍要靠读者在函数之间来回对照。

## 从用户操作走到图

用户点“单独生成每周七图”。启动器先带 `--download-only` 运行周图脚本。周图确定最近完整自然周，准备本年城市日值、上年同月、四站、区县和噪声，再计算并写出“每周图表数据台账.json”。检查通过后写完成标记。用户选择立即或稍后出图时，启动器带 `--existing-run-dir` 再运行。第二次从归档重新读取和计算，最后由 PowerShell 消费本轮 JSON，更新 Excel 和出图。证据：`generate_weekly_charts.py` L2606–2659、2693–2718、2528–2547。PowerShell 直接取城市周值、四站值、区县行等，见 `chart_runtime/update_weekly_excel_native.ps1` L247–326、386–394、455–487，另有日历、噪声分支。

```text
431a4a7  一条长流程：算日期 → 准备五种材料 → 内部计算 → 直接返回 JSON
c2cc171  算日期 → 五个准备函数 → 转交 16 个实参 → 计算并组装 JSON
3.1-R    算日期 → 五个准备函数 → 在相同位置按业务段计算 → 返回同一 JSON
离线城市                    ↳ 共用读取规则 ↲ 城市材料检查
台账边界  四站历史只填不存在的键；城市所有段清单一致后统一写盘
```

新旧定位：旧 `download_payload` L1713–2250，旧检查 L2252 起。当前总入口 L2307–2400，五段 L1731–2177，组装 L2180–2304，检查 L2403–2503。日期、来源选择及文件名要一起理解。建议把日期公式的重复收敛到项目已有的自然周、源切分函数和下文的小型材料规格函数。暂不做一个通包所有日期、路径、浏览器参数、台账状态的配置对象。传两个具体日期比传一个需要翻定义才知道有什么的对象更容易读。

## 五段准备和最终计算

| 文件、函数及行号 | 修改前的真实代码 | 建议修改后的代码 |
|---|---|---|
| generate_weekly_charts.py · download_payload L2315–2332 | `raw = run_dir / "原始数据"`，随后同时传 `raw=raw, run_dir=run_dir` | 入口建目录。只需复制文件的步骤收 `run_dir`，只操作当前材料目录的步骤收 `raw`，确实两用时在该函数内推导 `raw` |
| 同文件 · _prepare_current_city_daily L1750–1883 | `return current_daily, national_stations, city_reuse`；离线也读清单 | 保留三项返回。离线直接 `return daily, [], audit`；在线仍依次导入人工值、准备来源层、应用有效值、导出人工工作簿 |
| 同文件 · _prepare_prior_city_month L1897–1950 | `return prior_path, prior_cache` | 保留这一对。正常沿官方缓存，缺件才下载；本步骤的上年整月口径与今年城市周值不同 |
| 同文件 · _prepare_weekly_station_daily L1965–2053 | 局部 `valid_station_week_cache(path)` 只转调公开函数 | 在唯一调用处写 `lambda path: validate_station_week_file(path, week_start)`。保留缺口下载、失效清单提示和空值规则 |
| 同文件 · _prepare_county_comparison L2061–2117 | 两次计算 `date(cutoff.year, 1, 1)`，文件名和查询起点分开写 | 先 `county_start = date(cutoff.year, 1, 1)`，文件名用 `county_start`。保留专用站表与原始报表选项 |
| 同文件 · _prepare_weekly_noise L2120–2177 | `len(cached_noise) == required_noise_count` | 按实际需要的两类报表逐段记录缺件，详见下文。保留独立噪声下载入口 |
| 同文件 · _assemble_weekly_payload L2180–2304、调用 L2383–2400 | `return _assemble_weekly_payload(calendar_raw=calendar_raw, ..., week_start=week_start)` | 删除这个一次性转发接口。在入口最后按城市、四站、日历、区县、噪声写清计算及原 JSON 字段 |

- **五个边界来自业务。** 今年城市涉及来源层与人工值，上年城市只需指定年份完整月份审核，四站有自己的缺口和台账，区县必须选另一套站点，噪声有独立平台和跨年分段。上年城市和区县在外观上最像，都调用 `acquire_official_report`。这个现有函数已经封装缓存检查、复用、下载及注册，再包一层会把两套查询细节藏进参数。先保留两个业务入口。两处 `except OfficialReportCacheError` 可在整条 CLI 的已知业务异常集合中统一处理，但公开 `download_payload` 的异常边界也会变。此轮建议保留转换。
- **16 项都被读取，冗余发生在传递。** L2182–2197 中 `report_date/cutoff/week_start/prior_cutoff/calendar_reviewed/calendar_raw` 是日期和口径；前四个有推导关系，后二个记录实际取数段。`current_daily/station_records/prior_path/county_path/noise_paths` 是计算输入。`city_reuse/station_reuse/prior_cache/county_cache/noise_archive` 是追溯输入。它们无需再穿过一个只调用一次的 16 参数入口。不要在新函数里为凑参数数目重算日期，也不要把结果扔进一个键名无约束的临时大字典。
- **组装如何落地。** 把 L2199–2304 原体并入 L2383，依原顺序读去年表→算城市周值和四站→合并噪声→读区县→返回字段字典。这里保持“准备完五类才开始最后计算”的原失败顺序，避免前面计算报错后原来能保留的后续下载消失。四站提示及噪声提示仍在计算处。代价是入口重新变长，但新增部分只剩按材料计算和列 JSON 字段，具体下载、台账与选择仍隔离。如果现场对照发现入口依然难读，可按真正有独立意义的噪声处理抽出小段，不为函数行数拆组装。
- **逐步验收。** 先落 A49、A48、A51 的边界测试。组装单独一次只移动代码，基准和拟版有效输入的完整 JSON 深比较。不要同时调整记录顺序、舍入、日期策略或审计值。菜单标签、路径命名、PowerShell 读入和旧完成标记均保持。

## A49｜用一条材料读取路径代替两套猜测

| 文件、函数及行号 | 修改前的真实代码 | 建议修改后的代码 |
|---|---|---|
| generate_weekly_charts.py · select_city_run_snapshot L735–738 | `return effective if effective.exists() else raw_dir / "本年城市日值来源层台账快照.json"` | 由共同读取函数逐个检查有效值、来源层。只有两个路径都确实不存在才返回 `None` |
| 同文件 · weekly_preparation_status L2465–2502 | `except Exception: city_snapshot_valid = False`；只有城市项且为 True 时才走快照 | 先单独处理所有城市项。所选文件损坏时为失败，路径指向坏文件。只有共享读取函数确认无快照才选择 Excel |
| 同文件 · _prepare_current_city_daily L1754–1817 | 同时构造两个快照路径，重新判断读哪个，末尾读取国控站日志 | 调用 `_load_offline_city_materials(...)`，成功才归档复用的 Excel，随后 `return daily, [], audit` |
| 同文件 · _read_city_daily_snapshot L1649–1697 | `payload.get("records", {}).items()`；任何口径不符都说“来源层” | 先验证外部 JSON 的对象、记录表和行结构，明确标出损坏路径及快照类型，再做原口径和日期检查。两个已公开读取入口先保留 |

**实际走法。** 例如汇报日 2026-08-24，当前目录原始数据中同时有坏的“本年城市日值有效值台账快照.json”和看起来可用的 Excel。现在，检查选中坏 JSON → 捕获异常并只留下 False → 文件清单改去校验 Excel → 宣布城市项通过。离线生成重新选中原 JSON → 解析失败。上年来源、人工修正前后可能有不同浓度。恢复路径不能悄悄换成另一种材料。我用合成目录和替代的报表解析及校验调用了当前两条业务路径，得到 `status_all_valid True`、`generation_exception JSONDecodeError`。这复现分支差异，未验证平台导出文件。

```text
当前   选路径 → 验不通过 → 压成 False → 清单可回退 Excel
拟稿   先找有效值 → 若存在则读它 → 坏就指出该文件并阻断
拟稿   有效值缺 → 再找来源层 → 存在则读它 → 坏也阻断
拟稿   两者都缺 → 按审核、原始顺序找报表并读出 → 验周值 → 使用
```

下面是核心拟稿。路径选择和内容读取要紧挨着。若选中的文件在两步之间消失，读失败也按已选材料出错处理。

```python
# ── 读取离线城市快照，只有确实缺件才允许查下一层 ──
def _load_city_snapshot(raw, reviewed_period, raw_period):
    for filename, reader in (
        ("本年城市日值有效值台账快照.json", read_city_daily_effective_run_snapshot),
        ("本年城市日值来源层台账快照.json", read_city_daily_run_snapshot),
    ):
        path = raw / filename
        try:
            # 检查路径本身，目录、失效链接和无权限不算允许回退的缺件。
            path.lstat()
        except FileNotFoundError:
            continue
        except OSError as error:
            raise CityMaterialError(path, str(error)) from error
        try:
            # 选中的快照必须读通并满足本轮口径。
            daily = reader(path, reviewed_period=reviewed_period, raw_period=raw_period)
        except (OSError, ValueError, WeeklyChartError) as error:
            raise CityMaterialError(path, str(error)) from error
        return path, daily
    return None
```

- **契约。** `CityMaterialError` 是带 `path` 的 `WeeklyChartError`。共享的 `_load_offline_city_materials` 返回 `daily, source_paths, audit`，或抛出该业务错误。它先调用上面逻辑。读快照时保留原 data_type、审核和原始时段及布尔标记检查。用 `records = payload["records"]` 前先验证字段存在、各城市记录和每个日值是对象、日期可解析。把预期坏数据转成业务错误。数值列继续允许当前格式支持的空值，周 PM2.5 的可用性另外检查。缺失键及形状明确转换后，上面无需捕获 `AttributeError/TypeError` 来吞掉实现错误。
- **Excel 规则只写一次。** 从 `weekly_manual_filenames(report_date)` 的城市项取审核、原始文件名，审核段不存在于计划时不要求它。查当前目录优先，再查同日更早归档。为此把 L198–221 的“找可用路径”与 L222–225 的“复制到本次目录”分开。查找只读，检查和生成都用同一个次序和校验回调。审核段维持现有检查的目标城市数据要求，原始段仍核一整周，按审核→原始合并，原始覆盖规则保留。源表无目标城市现在会在离线生成也被拒绝，这是明确的兼容收紧。整月日历允许空值，现有代码也允许只展示实际日期，本轮不借机强制整月每天都有有效 O3。
- **读结果怎样走。** 检查入口按 `try: materials = _load_offline_city_materials(...)`、`except CityMaterialError as error` 生成城市项。失败项指向 `error.path`，不会再交给通用 Excel 状态分支。成功项映射回原审核与原始标签，快照对应同一个文件，Excel 对应各自文件；检查阶段只读。离线出图调用同一个函数，成功后才按原归档习惯复制选中的 Excel 到本次目录，并在审计中仍写本次目录路径。可避免“检查只能看当前目录、生成却能从同日找”的原差异。复读抛错和两次独立 CLI 之间的文件变化仍应阻断。
- **有意不统一的路径。** 在线继续从长期台账和人工值重新准备资料。离线不读当前工作簿的最新人工值。在线首次写两个快照和离线复用是两条业务路径。四站快照坏、Excel 有效也存在检查与生成不一致，见 L1979–1999、2486–2502。建议同样做到“有快照就按它判断”，作为独立用例确认，不与城市状态变量共用。
- **测试要到业务入口。** 用临时运行目录分别调用 `weekly_preparation_status`、`write_weekly_preparation_status` 和 `download_payload(..., existing_only=True)`。有效值与来源值故意不同，证明选的是有效值。损坏有效值且来源、Excel 同时有效，检查仍失败且生成抛带正确路径的业务错误。再覆盖仅有效来源、坏来源且 Excel 有效、仅本地 Excel、仅同日旧 Excel、两者皆缺、目录占用快照名及缺日期。其他业务材料用合成数据凑齐，下游禁止任何网络、人工表导入、长期台账写盘。快照偏好测试不能只停在原 L1380–1393 的选择函数上。原测试对自写规则变更要说明原因，不能顺手改断言迁就实现。

## A48 与 A51｜把补数与保存写成容易核对的顺序

| 文件、函数及行号 | 修改前的真实代码 | 建议修改后的代码 |
|---|---|---|
| generate_weekly_charts.py · prepare_station_daily_from_ledger L603–664 | `missing_set = set(missing)` 加双层字典推导，随后又刷新两个缺口变量 | 一个 `missing` 日期列表即可。加载后 `records = ledger["records"]`。按站查已有键，再按日留下应填项 |
| 同文件 · prepare_city_daily_from_ledger L1430–1468 | 先合并，再用 `if national_stations and national_stations != stations:`，每段都重设站表 | 用 `None` 表示尚未有第一份清单，先核对当前段，再解析及合并。全部成功后现有保存位置保留 |
| 同文件 · apply_weekly_city_effective_values L1577–1588 与调用 L1856–1880 | 返回的审计已含 `"effective_snapshot_file"`，调用者随后再设置相同键 | `_, effective_audit = apply_weekly_city_effective_values(...)` 后 `city_reuse.update(effective_audit)`。删第二次赋值，不改公开返回 |
| 同文件 · prepare_city_daily_from_ledger L1446–1447、1508–1514 | 每个来源的缺日列表保存一份，连续段计算两次 | 当场 `ranges = contiguous_date_ranges(missing)`，给下载循环和审计共用。快照仍保留实际缺失日期，不能用范围覆盖原字段 |

**A48 的真实代码** `generate_weekly_charts.py` L639–647。

~~~python
        # A48：旧归档仅用于补填缺失日期，台账里已存在的 (站点, 日期) 必须保持原值不被覆盖
        parsed = {
            station: {
                day: value
                for day, value in rows.items()
                if day.isoformat() not in ledger.get("records", {}).get(station, {})
            }
            for station, rows in parsed.items()
        }
~~~

**A48 拟稿位置** `prepare_station_daily_from_ledger`，在历史文件通过 L633–638 校验之后。

~~~python
        # 台账导入时已经检查 records 是字典。日期键存在即已有记录。
        fill_rows = {}
        for station, rows in parsed.items():
            stored_rows = records.get(station, {})
            for day, value in rows.items():
                # 平台明确导出的空值也有日期键，历史补数不能覆盖。
                if day.isoformat() not in stored_rows:
                    fill_rows.setdefault(station, {})[day] = value
        # 只把应填的行交给原合并函数，沿用真实查询段及文件来源。
        merge_station_daily_source(
            ledger,
            fill_rows,
            source_file=candidate,
            query_start=candidate_start,
            query_end=candidate_end,
        )
~~~

- **看日期有没有登记。** 同一天，站 A 已有 32，站 B 已经记录空白，站 C 没有这个日期。历史报表里三站都有 17。只有 C 可以补。不能用 `if not value`，否则零和空白都会误被当成不存在。写入共用 `merge_station_daily_source`，保留来源文件、查询日期与变更历史。对源文件完整性继续用 `validate_station_daily_range`，覆盖了空值合法却缺整行非法的区别。
- **一份缺口状态足够。** 七天缺日用于“候选是否覆盖这几天”、历史合并之后是否继续、最终哪些连续日期要上网。当前只把 set 放进遍历和真假判断，没有需要集合查找的地方。令候选搜索 `for root in historical_roots if missing else ()`，缺口为空就不扫描归档。保留 `initial_missing` 供快照留证，历史每成功一份后重算同一个 `missing`，避免维护两份清单。保留修改时间与路径倒序。当前允许历史候选填它查询范围内其他缺的站日。若要限制到本周，属于另一个业务决定。建议本次保持。依旧每份已接受的四站材料落盘，后段失败可续跑。最后物化后的 JSON/Excel 是本轮视图和人工材料，与正式台账写入分开。
- **A48 验证。** 保留基准 L1411–1455 的四站反例，增加同日只缺一个站、另一站已有空值、两个归档都能补同一日、台账齐全时不扫归档。对比没被填的记录完整字典，含来源字段。验证历史解析失败时后续候选仍可试，下载补段仍遵循原刷新策略。已有完整段时无需执行全仓扫描。

**A51 的真实关口** `generate_weekly_charts.py` L1461–1468。

~~~python
            downloaded_files.append(str(downloaded.resolve()))
            # A51：先核对全部下载段的国控站清单是否一致，不一致则抛错阻断
            if national_stations and national_stations != stations:
                raise WeeklyChartError("城市日值补下载使用的国控站清单不一致。")
            national_stations = stations
    # 全部段均校验通过后再统一写盘，防止半截脏数据落入正式台账
    if updates:
        save_city_daily_ledger(ledger_path, ledger)
~~~

**A51 拟稿关口。** 在 L1448 下载返回后先做下列判断，后续才读表与合并。旧签名仍以空列表表示没有发生下载，返回时用 `national_stations if national_stations is not None else []`。

~~~python
            downloaded, stations = downloader(source_kind, range_start, range_end)
            # 第一段只建立参照，之后每段都对照第一份站表。
            if national_stations is None:
                national_stations = stations
            elif national_stations != stations:
                raise WeeklyChartError("城市日值补下载使用的国控站清单不一致。")
            # 清单一致后才读本段并合入内存，循环结束再统一写盘。
            parsed = parse_city_daily([downloaded])
~~~

- **在循环外设 `national_stations = None`。** 第一张站表由生产下载函数验证数量与编码，见 `generate_briefing.py` L347–373，现有工作表会提供非空列表。None 的用途是区分尚未拿到首段与回调确实交回空列表，避免用空列表的真假值代替下载阶段。若有自制下载回调，应遵守返回已核验站表的约定。顺序是否允许变化本轮保持原列表比较，避免暗改等价定义。
- **为什么不缓存在另一个批次列表。** 当前只有本次读入的 ledger 被修改，校验异常时它会随调用退出，正式文件保持原字节。把所有段再放进一个待提交列表只会多一份内存和阅读成本。先下载 → 对清单 → 合并内存 → 所有段走完只保存一次就够。可以保留此前成功下载的原始文件供排查。之后导出工作簿失败不回滚台账。该设计也没有解决跨进程并发写入。
- **A51 验证。** 一段、两段相同、第二段不一致、第二段下载失败、第二段清单对但报表坏、根本无需下载。拍下旧台账字节，全成功才核对只调用一次保存。失败时还检查有效值工作簿导出与有效快照写出都未开始。细分测试可复用基准 L1457–1504，另加真实临时 JSON 序列化的成功用例。不要让假的 `validate_city_daily_range` 替代覆盖日期验证的新用例。

## 噪声和局部重复

| 文件、函数及行号 | 修改前的真实代码 | 建议修改后的代码 |
|---|---|---|
| generate_weekly_charts.py · _prepare_weekly_noise L2131–2175 | 过滤 None、数够几段，再用文件头重查缺件 | 按噪声段描述逐项找，返回 None 就记录准确文件名。检查、准备与下载后验收共用段日期及文件名 |
| 同文件 · run_noise_download L1220–1241 | 按通配符挑最新文件，没审核段无条件继续 | 按本次截止日应有的精确文件名挑选并校验。元旦前两日由段列表决定是否查审核，保持原下载归档 |
| 同文件 · build_sample L1340–1351、当前组装 L2232–2243 | 两份缺测列表与提示 | 共用 `_noise_missing_records(noise_site_checks)`，缺测日期由计算层保证存在 |
| 同文件 · _reuse_previous_file L188–225 | 统一 `accepted` 包含文件头、可选语义校验和宽泛兜底 | 保留候选判定。拆出只读查找供 A49 共用，复制仍由原调用入口负责。异常窄化要先盘点真实解析器异常 |
| 同文件 · require_manual_file L1721–1728；调用 L1793–1808、1903–1905、1993–1995、2064–2066 | `if prior_path is None: require_manual_file(prior_path, prior_name)` | `prior_path = require_manual_file(_reuse_previous_file(run_dir, prior_name), prior_name)` |
| 同文件 · _download_with_retry L229–245 | `last_error = error`；循环后 `raise last_error or ...` | 删除两处 last_error 和末尾兜底，保留成功 return、第二次失败原异常 and 第一轮等待提示 |
| 同文件 · city_week_payload L741–776 | `city_week_payload(daily, week_start)` | 保留，此前删除的 cutoff 已无引用。保持七码与周 PM2.5 的错误提示 |
| 同文件 · parse_noise_query_rows L1018–1028 | `record["站点"] = site`、规范日期和类型 | 保留写回。后续计算接受合成或直接输入，仍核类型、日期与数值。不另建整套行类型 |

**噪声的真实分支** `generate_weekly_charts.py` L2155–2175。

~~~python
    # 一月1—2日可能没有可下载的“末两日前审核段”。其余日期需要两段齐全。
    required_noise_count = 1 if reviewed_end < date(cutoff.year, 1, 1) else 2
    if len(cached_noise) == required_noise_count:
        noise_paths, noise_archive = cached_noise, raw
    else:
        if existing_only:
            missing_noise = [
                filename
                for _, filename in weekly_manual_filenames(report_date)
                if filename.startswith("噪声")
                and not _valid_cached_download(raw / filename)
            ]
            raise WeeklyChartError(
                "手动补数目录缺少文件或文件内日期/站点不完整："
                + "、".join(missing_noise)
                + "。请查看“原始数据\\手动补数说明.txt”。"
            )
        noise_paths, noise_archive = _download_with_retry(
            "噪声周表达标率数据",
            lambda: run_noise_download(cutoff, run_dir),
        )
~~~

**拟稿主体** `_prepare_weekly_noise`。小函数 `_weekly_noise_segments(cutoff)` 产出 `(filename, start, end)`，审核段在有效时先产出，最后总有原始段。沿用 L2122–2130 日期公式和文件名。手工指南、检查和 `run_noise_download` 使用同一规格。

~~~python
    noise_paths = []
    missing = []
    for filename, start, end in _weekly_noise_segments(cutoff):
        # 文件头通过仍不够，必须覆盖此段所需日期与站点。
        path = _reuse_previous_file(
            run_dir, filename,
            lambda candidate: noise_file_has_coverage(candidate, start, end),
        )
        if path is None:
            missing.append(filename)
        else:
            noise_paths.append(path)
    # 离线只提示未通过完整校验的文件，线上沿用原组合下载。
    if not missing:
        return noise_paths, raw
    if existing_only:
        raise WeeklyChartError(
            "手动补数目录缺少文件或文件内日期/站点不完整："
            + "、".join(missing)
            + "。请查看“原始数据\\手动补数说明.txt”。"
        )
    return _download_with_retry(
        "噪声周表达标率数据", lambda: run_noise_download(cutoff, run_dir)
    )
~~~

- **消掉二次猜测。** 文件头合格、内容少一天时，当前第二次只查文件头，报错清单可能空白。第一次找不到合格材料时就记下名字。该回调在本次查找中立即运行，循环后不保存，闭包参数不会窜到下一段。下载后优先按精确文件名而非同前缀最新文件。下载端文件名见 `noise_briefing/noise_download.py` L836–878。先用合成归档确认日报正常与备用转换都产出正式名称。少段、晚年跨年边界、旧同名前缀文件混入等均要测。保留合并时原始覆盖审核及单日缺一站的分母规则。提示“三段”改为“周报噪声日均数据”。
- **缺测怎么传出。** 计算 L1153–1164 每站总写入 `"缺测日期"`，因此共享函数可直接用 `for day in check["缺测日期"]`。返回的列表仍每项三个字段，站点与日期顺序维持本次运行既有顺序。保留打印条件，不改分母。样例目前造齐七站，自身永远不会产生缺测警告，但字段仍供正式模式和一致性检查复用。
- **一条不改的判断。** `_valid_cached_download` 判文件头合格，语义回调判站点、日期和口径，两者不是一次检查。原 Batch 3 已经去掉对同一候选重复调用文件头检查。进一步把 `_valid_cached_download` 从整文件读改为只读头需要单独核大文件长度、JSON 语法、短 ZIP、I/O 失败，目前不把这件事混进本批。对 `accepted` 的语义错误，目前 `Exception` 会把编程错误当坏候选。引入只读查找时至少让快照边界捕获明确的数据错误。报表语义校验可先保留兼容，再用坏 Excel、乱码、表结构错误的样本确定 `DailyChartError / WeeklyChartError / OSError` 和底层读表异常如何归一，避免突然失去旧归档回退。
- **薄包装和重试。** `require_manual_file` 自己已经检查 None，先用一次调用结束。若 A49 共用加载器接管城市 Excel，直接替换旧城市两处。上年和区县仍可用这一行。重试的 loop 固定两轮，正常返回或第二轮抛出，没有第三个可到达出口。旧 `except Exception` 同时罩住平台自动化和拼装错误，压窄范围需 Playwright/读表异常契约。先删不可达兜底，行为覆盖第二次成功、第二次原异常、首次成功无等待。
- **定位四站重复解析。** L2026–2035 的段校验在重试内部，不合格时清理本次错误文件并重试。L671–673 则在合并前验证写入台账的内容，也保护其他调用者传来的路径；公开下载回调只承诺返回 Path。直接删任一处会失去重试或台账写前防线。若以后要只解析一次，先明确谁交付“已校验的站日数据”，再把路径/数据一起交给合并方，并让旧接口测试覆盖。离线快照 L1717 也先按“至少有一个有效站点/日”试算，正式组装 L2201–2203 再算出图七行，当前值得保留独立校验，避免把空观测与不存在记录混为一谈。

## 逐项防御与状态判断

| 文件、函数及行号 | 修改前的真实代码 | 建议修改后的代码 |
|---|---|---|
| generate_weekly_charts.py · _prepare_current_city_daily L1750–1753、1796–1817 | `current_paths = []` 在所有模式建立；离线另读 `national_stations.json` | 路径列表只在无快照的 Excel 分支构造，离线站表读取整段删掉 |
| 同文件 · _prepare_current_city_daily L1881–1882 与四站 L2004–2008 | 城市没下载时回找旧全国清单，四站下载前检查是否仍缺 | 当前保留。四站台账本地齐备时不应仅因缺站表而失败；回找逻辑还给本次归档复制来源留证，移动前要决定兼容 |
| 同文件 · download_payload L2331 起 | `existing_only` 决定是否下载、读旧归档及写人工值 | 模式布尔量保留，并在每段入口明显分开。只有提示文字需要时就地表达，`action_word` 不作为跨层状态 |
| 同文件 · weekly_preparation_status L2465–2485 | `city_source_snapshot = ...` 仅赋值；`city_snapshot_valid` 把缺件、坏件混在一起 | 直接删未用路径；用上文材料结果或带路径业务错误，不另存共同真值标志 |
| 同文件 · _prepare_current_city_daily L1867–1880、组装 L2262–2266 | city_reuse、station_reuse 都进入 JSON | 保留状态和来源，名称可局部解释为审计。只删同一个有效快照路径的重复赋值 |
| 同文件 · _assemble_weekly_payload L2263、2299–2302 | 上年、区县缓存审计，噪声归档和区县文件路径一同返回 | 保留字段与值，不因渲染器不直接用就删。现有测试核缓存状态，复核清单也依赖来源记录 |
| 同文件 · progress L110–116、main L2606–2609 | `QUIET_OUTPUT = options.quiet` 影响后续函数内调用 | 当前保留，明确这是本进程的进度显示。若未来需要长寿命进程内并发再改显示参数传递 |
| 同文件 · _read_city_daily_snapshot L1656–1678、city_week_payload L749–753、calendar_values L795–797 | 口径校验、周 PM2.5 无值失败、日历空项跳过 | 三种条件按职责保留。加载成功不保证每个值可用于排名，也不要求日历缺测值补零 |

- **QUIET 的代价。** 启动器两次启动独立子进程并传 quiet。正常进程只执行一次 main。它不影响数据选择，重要缺测提示与错误目前仍直接打印。去掉会改用户输出，把 quiet 作为十多个 helper 的参数也会增加跳转。若将来同进程多次 main 后要恢复调用前的显示状态，可在入口保存并还原，但当前不用再引入日志框架或全局上下文对象。
- **快照可靠性。** 生产程序和离线手工材料之间是外部输入边界，文件丢失、大小不符、错误根类型、错误日期都有真实触发路径。只凭对象键名不能保证值可用。程序自己刚从 `calculate_noise_rates` 得到带缺测日期的站点记录，才有理由删 `.get(..., [])`。同理，四站台账 loader 已保证顶层 records，历史补缺可用直接索引，但允许某站还没有自己的字典。
- **什么时候保留宽捕获。** CLI 的未知异常要保留 traceback，L2721–2727 已完成，保留。清单逐项继续用可预期的业务/数据错误显示失败，快照分支不再把所有异常归为缺材料。历史文件找不到、损坏可跳下一份，真实异常集合要由报表解析确认；一份历史报告文件名长得像日期却是无效日，当前 L629–630 在 try 外会直接中断，可把这两个 `fromisoformat` 的 ValueError 按无效历史候选跳过。对当前输出文件的复制失败要报告，不伪装成能继续的候选校验失败。
- **噪声站名和数值。** L1023 解决按规范整七站的精确匹配，后续不再补另一条通用站名清洗。按日期再解析、读取带标记 Ln、站型转数字仍用于接收不同来源及样例记录。好与坏的值规则要一起证明，当前建议保留。测试里七站尾空格案例已有覆盖。
- **保留第二次预检。** `main` 准备后还检查归档文件，能发现数据虽然已进入内存但这次留下的文件无法支持离线。它和最终出图之间也可能有人手动换文件。建议统一规则，保留归档验证和生成时实际读取两项职责。失败分支再次写清单的重复 I/O 可以以后单独梳理，避免靠一个状态标记掩盖首次检查中途失败的诊断。

## 按用户阅读顺序复审和验收

从 `briefing_launcher.py` L436 起读到 L474 的离线调用，再到周图 `main`、`download_payload`。读准备过程时只展开正在关心的那个材料函数。选城市材料时一路可以追到有效值的生产处与本轮消费处。选四站时一路可以追到缺口、历史文件、本轮数据、快照和工作簿。其余材料只需看到“去哪取、拿回什么”。回到入口末尾能按相同次序找到计算和 JSON 字段。修改的评价是能否少追一次状态、少理解一层转发，并能从外部行为解释每条校验。更长的局部循环可以比双层推导更容易独立维护。

实施建议分三步。第一步封住 A49，连同必需的只读候选查找和业务路径用例。第二步收掉 A48/A51 中间状态与明确无用的操作，保住现有两条可靠性边界。第三步处理组装、噪声与小型重复，每步单独验证。拟稿中的行和接口要随实施基准重新定位。

- **比较 JSON 的方式。** 用同一组完全隔离的、有效的临时资料跑基准和实施稿的离线生成数据路径，拦截渲染和所有外部访问，逐字段深比较城市周值、排名、四站及缺测、日历领先日期、区县、噪声记录和审计项。两份工作路径不同导致字符串绝对路径不同时，先统一临时根路径再比较。固定时间和哈希种子避免把不同运行环境扰动当成这次变更。对预期从“检查通过”变为“坏快照阻断”的输入单独断言，不纳入正常 JSON 等价。
- **覆盖日期与恢复。** 同月周、跨月周、月份 9/10 切换、元旦头两天与上年闰月，缺测单站和整日全空，完整复用/缺段/先前坏文件加后一份有效候选均做离线练习。涉及下载函数用临时文件替代，失败前后的台账只取沙盘副本。实施后运行关联测试，并核对 PowerShell 消费的原有字段。
- **本轮证据。** 现场用临时输入运行了 A49 双入口复现，当前版本的 `tests.test_weekly_charts.SnapshotSelectionTests` 4/4 通过。工作区能定位已有归档目录，但没有读取或运行真实归档，也没有执行全套测试及新旧 JSON 等价。提案中的代码是设计对照，待确认才实施并验证。没有向真实业务台账、项目源码或 Git 写入。

## A49 两条调用路径的最小对照

共同读取函数返回的路径按用途使用。快照只返回一个路径。Excel 返回按审核、原始顺序排列的两个路径，或者仅原始一个。下面示例省略现有标签拼装，完整规则见前文。

| 文件、函数及行号 | 修改前的真实代码 | 建议修改后的代码 |
|---|---|---|
| generate_weekly_charts.py · weekly_preparation_status L2495–2502 | `if "current_calendar_" in filename and city_snapshot_valid:`；其他项最后进入 `is_valid(path)` | 先统一处理所有城市项并 `continue`，城市失败不会进入下面的通用文件检查 |
| 同文件 · _prepare_current_city_daily L1754–1817 | 选择、读取、生成审计和读取站表都写在离线分支 | 取得共享读取结果后只做本次归档所需动作，再返回相同数据接口 |

~~~python
# 检查入口：城市报表是同一组材料，只做一次选择。
try:
    _, city_paths, _ = _load_offline_city_materials(run_dir, calendar_reviewed, calendar_raw)
except CityMaterialError as error:
    city_items = [(label, False, error.path) for label, _ in city_entries]
else:
    if len(city_paths) == 1 and city_paths[0].suffix == ".json":
        # 一份快照同时代表两段，仍可保留原来的人读标签。
        city_items = [(label, True, city_paths[0]) for label, _ in city_entries]
    else:
        city_items = [
            (label, True, path)
            for (label, _), path in zip(city_entries, city_paths, strict=True)
        ]
~~~

~~~python
# 离线生成入口：使用检查侧相同的规则，坏快照异常直接交给 CLI。
if existing_only:
    daily, source_paths, audit = _load_offline_city_materials(
        run_dir, calendar_reviewed, calendar_raw
    )
    # 这里只归档已采用的 Excel，不查找另一份材料。
    if audit["status"] == "existing_run_official_files":
        audit["source_files"] = _archive_selected_city_reports(source_paths, raw)
    return daily, [], audit
~~~

对照用例需要在失败时同时检查状态行路径和 CLI 失败原因。成功时用故意不同的人工值和来源值核对实际城市周数值，避免把“路径看起来选对”误作“输出用对了资料”。这里的 `strict=True` 要求共享加载器按约定为每个必要 Excel 段返回一项。若两者长度不同，是内部错误，需要抛出而不能悄悄丢掉某个标签。
