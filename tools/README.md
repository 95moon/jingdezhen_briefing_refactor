# 维护工具

日常运行请双击根目录 `START_BRIEFING.bat`；首次安装用 `START_HERE.bat`。

## 统一维护入口

双击本目录 `MAINTENANCE.bat`，它会自动定位项目根目录，因此也可以从其他工作目录启动。

| 功能 | 用途 | 原入口 |
|---|---|---|
| 1 | 刷新空气平台登录 | `START_LOGIN.bat` |
| 2 | 统一数据下载中心 | `START_DOWNLOAD_CENTER.bat` |
| 3 | 噪声日报菜单 | `START_NOISE.bat` |
| 4 | 指定日期调试预览 | `START_DEBUG_PREVIEW.bat` |
| 5 | 前一日17时预测 | `START_FORECAST.bat` |
| 6 | 导入历史数据后重新训练 | `RETRAIN_AFTER_IMPORT.bat` |
| 7 | 打开 Jupyter 调试笔记本 | 原安装脚本的调试入口 |
| 8 | 打包精简版 EXE | `build_daily_briefing_lite_exe.bat` |
| 9 | 运行离线回归测试 | 测试文件原先分散在根目录 |

重新训练会修改模型，需要先放好 `forecast_data/manual_import` 中的数据；菜单会要求确认。打包需先在项目 Python 环境安装 PyInstaller，生成的 EXE 仍放在根目录供本机使用，并由 `.gitignore` 排除。

## 从代码仓库部署

仓库不包含本机凭据、训练模型和业务历史数据。安装 Python 依赖并不等于恢复现有业务状态；新电脑还需按实际情况安装 Excel/WPS、Node 及脚本引用的 `@oai/artifact-tool` 组件，准备模型/历史数据，并重新配置和登录。

现有模型不要反复初始化。预测 API 配置在主菜单功能7的功能1；确需从原始文件重建模型时先查看：

```powershell
.\.venv\Scripts\python.exe forecast_system.py bootstrap --help
```

旧初始化脚本保存于 `legacy/SETUP_FORECAST.bat.txt`，包含个人电脑绝对路径，仅供参考。

## 自动检查

在任意工作目录执行 `MAINTENANCE.bat --check` 可以只检查解释器和入口文件是否存在，不会登录、下载、训练或打包。它不验证第三方依赖是否齐全。

旧 BAT 的原内容可以在 Git 提交 `07fa0b4` 中查看。若有外部快捷方式或计划任务指向旧 BAT，请改为上述菜单或对应 Python 命令。
