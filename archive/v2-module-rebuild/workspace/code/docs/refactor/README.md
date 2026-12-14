# 分批重构记录

这些说明来自截至第十六批的本地重构记录，只包含任务、改动和验证范围，没有上传内部业务数据、备份包、密钥或登录记录。

| 批次 | 内容 |
| --- | --- |
| [第三批](BATCH03_RECORD.md) | 城市七天对比计算 |
| [第四批](BATCH04_RECORD.md) | 年/月累计计算 |
| [第五批](BATCH05_RECORD.md) | 单日城市数据整理 |
| [第六批](BATCH06_RECORD.md) | 表头和城市日值解析 |
| [第七批](BATCH07_RECORD.md) | 同期剔沙报表解析 |
| [第八批](BATCH08_RECORD.md) | 共用数字/日期、小时报表及临时状态统计 |
| [第九批](BATCH09_RECORD.md) | 城市日值台账业务规则与文件接口分开 |
| [第十批](BATCH10_RECORD.md) | 城市日值台账文件接口拆分 |
| [第十一批](BATCH11_RECORD.md) | 每日五图离线材料准备拆分 |
| [第十二批](BATCH12_RECORD.md) | 官方报表缓存模块拆分 |
| [第十三批](BATCH13_RECORD.md) | 每日五图官方输入模块拆分 |
| [第十四批](BATCH14_RECORD.md) | 每日五图 payload 组装拆分 |
| [第十五批](BATCH15_RECORD.md) | 城市日值质控规则拆分 |
| [第十六批](BATCH16_RECORD.md) | 全省站点小时交叉质控拆分 |

历史记录里的workspace/code、safety、records等路径，指本机重构工作区的布局，不是本Git仓库内的全部路径。离线样例和检查证据仍在本机受限目录，未上传。后续会将可公开的小型模拟测试逐步整理到仓库；当前不要把这些路径描述理解为克隆后可直接复现整套业务。

最新状态见根目录[REFACTOR_STATUS.md](../../REFACTOR_STATUS.md)。
