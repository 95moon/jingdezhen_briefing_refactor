# 2026 年旧模块拆分试验（非正式 V2.0）

本目录用于回看历史实验，不能作为完整运行安装包。主项目分支基线为 `b9b5431c`。
旧仓库对照基线为 `6c0b772`；仅保留六次改造涉及的源码和文本，按原提交顺序回放。未导入旧 Git 历史、业务材料或运行备份。
第一笔归档提交准备旧对照文件，并去掉分支工作树中继承的天气密钥明文；历史对照副本同样用环境变量读取。原提交保留在各自源仓库。

| 顺序 | 旧提交 | 原提交说明 |
| --- | --- | --- |
| 1 | `2233610` | refactor: separate air-quality calculations and report parsing |
| 2 | `e5a5503` | refactor: split ledger, materials, and report cache modules |
| 3 | `2567f2f` | refactor: split official validators and station ledger |
| 4 | `ba1517c` | refactor: extract daily chart payload assembly |
| 5 | `896f8f9` | refactor: extract daily city quality rules |
| 6 | `35d6ad1` | refactor: extract station daily cross-check rules |
