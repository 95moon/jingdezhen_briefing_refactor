# 自动化测试

在项目根目录运行：

```powershell
.\.venv\Scripts\python.exe -m unittest discover -s tests -t . -p "test_*.py"
```

也可以打开 `tools/MAINTENANCE.bat`，选择功能9。

部分用例会读取本机归档样本或调用 Node 组件；只有代码的新电脑可能缺少这些依赖。本机整理前已有288个用例通过。

根目录的 `test_bailian_vision.py` 虽以 test 开头，实际上是预测程序直接导入的视觉识别模块，因此保留在源码目录，不随测试移动。
