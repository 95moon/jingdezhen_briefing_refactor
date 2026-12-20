# Python 语法库（结合项目真实代码按需积累）

> **用途与维护规则**：
> 1. 本文件只记录你在阅读/修改本项目源码时**真正问过、学过的 Python 语法**，不背整本语法书。
> 2. **已入库语法不再重复长篇解释**：后续主对话或 Side Question 讲解代码时，凡本库已有的语法默认不重复展开（必要时只附标题提示“见《Python 语法库》对应条目”）；**只精讲本库尚未收录的新语法，或你主动表示忘记、需要复习的条目**。
> 3. **追加入口**：每次新解释完一段源码里的陌生语法后，同步补充到本库对应分类下，并写明“来自哪个真实文件/函数”以及“平时还会遇到什么写法”。

---

## 目录索引（快速查重）

- **一、函数定义与类型标注**：`def`、`参数: 类型`、`-> 返回值类型`、`lambda` 匿名函数、`Callable`、`TypeVar`
- **二、文件读写与上下文管理**：`with ... as ...`、`path.open("rb")`、`b""` 二进制字节串、`stream.read(N)` 游标分块读取
- **三、循环与迭代器**：`for ... in ...`、`iter(可调用函数, 哨兵停止值)`
- **五、字典与表达式**：`get`、`items`、键值对拆包、嵌套字典推导式、`dict`、条件表达式、`is not None`、索引与关键字参数、`return`
- **四、标准库与常用对象方法**：`hashlib.sha256()`、`.update()`、`.hexdigest()`

---

## 一、函数定义与类型标注

### 1. `def 函数名(参数: 类型) -> 返回类型:`（函数定义与类型标注）
- **首次提问出处**：`official_report_cache.py` L35 `def file_sha256(path: Path) -> str:`
- **白话解释**：
  - `def`（define）告诉 Python“我要开始定义一个函数”。
  - `path: Path` 叫**参数类型标注**，意思是“希望调用方传进来一个 `pathlib.Path` 路径对象”。
  - `-> str` 叫**返回值类型标注**，箭头 `->` 读作“返回”，表示函数算完后交出一个字符串 `str`。
  - 末尾的冒号 `:` 表示“函数头结束，下面缩进 4 格的都是函数体”。
- **工程注意**：`: Path` 和 `-> str` 在 Python 运行时默认**不会强行拦截报错**，主要是给人类读者和 VS Code 看的说明书（让编辑器知道 `path` 后面能点出 `.open()`）。
- **常见关联**：项目里几乎所有新函数都带这种标注，如 `-> dict[str, object]`、`-> list[Path]`。

### 2. `lambda: 表达式`（匿名函数 / 一行小函数）
- **首次提问出处**：`official_report_cache.py` L38 `iter(lambda: stream.read(1024 * 1024), b"")`
- **白话解释**：不想单独用 `def` 起名字写个两三行函数时，用 `lambda` 现场捏一个“没有名字的迷你函数”。冒号前面写参数（这里冒号前为空，表示**不需要参数**），冒号后面写它被调用时要返回的结果。
- **为什么不能去掉 `lambda:` 直接写 `stream.read(...)`？**
  - `stream.read(...)` 是**立刻执行一次读取，把读到的结果交出去**；
  - `lambda: stream.read(...)` 是**打包成一个“去读一次的动作”交出去**，让接收方（比如 `iter`）决定什么时候去按按钮执行、执行多少次。
- **常见关联**：在 `acquire_official_report(..., validator=lambda path: ...)` 里也用来把“一小段校验逻辑”当参数传进去。

### 3. `Callable[[参数类型], 返回类型]` 与 `TypeVar`（函数类型和关联类型）
- **首次提问出处**：`jingdezhen_air/portal/access_lock.py` L31、L233–253，`platform_locked()`。
- **先看最里面的类型**：`Callable[..., _Result]` 表示“一个参数签名暂不细写、调用后返回 `_Result` 的函数”。这里的 `...` 是类型标注里的省略号，表示不逐项列出参数。
- **再看外面一层**：
  ```python
  Callable[[Callable[..., _Result]], Callable[..., _Result]]
  ```
  外层 `Callable` 的参数列表里只有一个类型，所以它接收一个函数；这个输入函数的类型是 `Callable[..., _Result]`。外层 `Callable` 的返回类型也是 `Callable[..., _Result]`，所以它返回另一个函数，返回值类型仍写作 `_Result`。
- **放回真实代码**：`platform_locked(platform)` 返回内部的 `decorate`；`decorate(function)` 接收原函数，再返回 `wrapped`。因此 `platform_locked()` 的 `->` 后面描述的是 `decorate` 的类型。
- **`TypeVar` 的作用**：`_Result = TypeVar("_Result")` 声明一个类型变量。类型检查器可以把它关联到原函数的返回类型，并要求装饰后函数仍返回同一种类型。例如项目中的 `download_text_report()` 返回 `Path`，套上 `@platform_locked(AIR_PLATFORM)` 后，其返回类型仍可按 `Path` 检查。
- **范围说明**：这里的 `...` 没有保留原函数具体的参数列表，所以这个标注主要关联返回类型，不完整描述原函数的参数类型。类型标注供编辑器和类型检查器理解，不会在运行时加锁；实际加锁发生在 `wrapped()` 执行 `with platform_access(platform)` 时。

### 4. `@工厂(配置)(函数)` 与 `functools.wraps`（带参数的装饰器）
- **提问出处**：`jingdezhen_air/portal/access_lock.py` L233–253，`platform_locked()`、`decorate()` 和 `wrapped()`。
- **定义函数时的等价展开**：
  ```python
  def download_city_daily_data(...):
      ...

  decorate = platform_locked(AIR_PLATFORM)
  download_city_daily_data = decorate(download_city_daily_data)
  ```
  所以 `@platform_locked(AIR_PLATFORM)` **不是**一次把两个参数传给 `platform_locked()`。先调用 `platform_locked(AIR_PLATFORM)` 得到 `decorate`，再把刚定义的函数交给 `decorate`。原函数名随后绑定到 `decorate` 返回的 `wrapped` 函数。
- **以后调用时**：调用 `download_city_daily_data(...)` 实际会调用 `wrapped(...)`；`wrapped` 进入平台锁，再用 `function(*args, **kwargs)` 调原函数并返回结果。
- **`@wraps(function)` 的效果**：它把原函数的名称、文档字符串、模块名和类型标注等信息复制到 `wrapped`，并留下 `__wrapped__` 指向原函数，便于帮助、调试和检查工具识别原函数信息。名字仍绑定的是包装函数，只是包装函数保留了原函数的可见信息。

---

## 二、文件读写与上下文管理

### 1. `with ... as 变量:`（上下文管理器 / 自动关门）
- **首次提问出处**：`official_report_cache.py` L37 `with path.open("rb") as stream:`
- **白话解释**：专门用来管“借用外部资源（打开文件、拿锁、连数据库）”的固定句式。`as stream` 把打开后得到的文件读取通道临时命名为 `stream`。
- **核心价值**：只要 `with` 下面缩进的代码跑完了——**哪怕中间突然报错抛异常**——Python 离开这个缩进块时都会**自动帮你关闭文件**，防止文件句柄泄漏或文件被一直占用删不掉。

### 2. `path.open("rb")`（二进制只读模式打开文件）
- **首次提问出处**：`official_report_cache.py` L37
- **白话解释**：
  - `r` = read（只读，不修改文件）；
  - `b` = binary（**二进制模式**，按原始字节原样读取，不做文本编码转换）。
- **什么时候用 `"rb"` vs `"r", encoding="utf-8"`？**
  - 读 `.txt`、`.json`、`.csv` 等纯文本时用 `"r"`（需要指定 `encoding="utf-8"`）；
  - 读 `.xls`、`.xlsx`、`.png`、算文件哈希等**非纯文本文件**，必须用 `"rb"`。

### 3. `b""`（二进制字节串 `bytes` 字面量）
- **首次提问出处**：`official_report_cache.py` L38 `b""`
- **白话解释**：引号前面带个 `b`，表示里面装的是**原始字节序列（`bytes`）**，而不是普通人类文字（`str`）。`b""` 就是“0 个字节的空字节串”。
- **为什么不能写成 `""`？** 因为用 `"rb"` 二进制模式读文件读到末尾时，Python 返回的是空字节 `b""`；如果拿去跟文字 `""` 比较，`b"" == ""` 结果永远是 `False`，循环就会死循环停不下来！

### 4. `stream.read(N)`（带“书签游标”的按上限读取）
- **首次提问出处**：`official_report_cache.py` L38 `stream.read(1024 * 1024)`
- **白话解释**：两个最容易误解的点：
  1. **有自动往前走的“书签”**：`stream` 内部记住自己读到第几个字节。每调一次 `read(N)`，就从书签当前位置往后读，**读完书签自动挪到新位置**，下次接力往后读，不会每次都从头读。
  2. **`N` 是“最多读多少”，不是“必须凑满才读”**：比如剩 0.5 MB 时调 `read(1 MB)`，它会立刻把剩下的 0.5 MB 全部交出来；直到书签彻底踩到文件末尾（前面剩 0 字节），再调一次 `read(1 MB)` 才会返回 `b""`。

---

## 三、循环与迭代器

### 1. `iter(可调用函数, 哨兵停止值)`（双参数版 `iter` 循环读取）
- **首次提问出处**：`official_report_cache.py` L38 `for chunk in iter(lambda: stream.read(1024 * 1024), b""):`
- **白话解释**：平时 `iter(列表)` 只传 1 个参数；但传 **2 个参数**时，Python 会开启“反复调用直到遇见暗号”模式：
  1. 每一轮循环，调用一次第一个参数（那个零参数的 `lambda` 函数，即读 1 MB 数据）；
  2. 看读出来的结果是不是等于第二个参数 `b""`（“哨兵停止值”，代表文件读到底了）；
  3. 如果不是 `b""`，就把这块数据交给 `for chunk in ...` 的变量 `chunk`，执行循环体；
  4. 一旦读出 `b""`，`iter` 自动结束循环。
- **为什么分 `1024 * 1024`（1 MB）块来读？** 防止遇到超大文件时一口气全塞进内存，分块每次只占 1 MB 内存，读写稳健。

---

## 四、标准库与常用对象方法

### 1. `argparse.ArgumentParser` 与 `parse_args()`（命令行参数解析）
- **首次提问出处**：`jingdezhen_air/workflows/briefing.py` L120 起，`parse_args()`。
- **用途**：把用户在命令行输入的选项转换成一个 `argparse.Namespace` 对象，后续代码通过 `args.date`、`args.state` 等属性读取。
- **逐步流程**：`ArgumentParser(...)` 创建命令行规则；每次 `add_argument(...)` 登记一个选项及其转换方式、默认值或开关行为；最后 `parser.parse_args(argv)` 读取输入并返回 `Namespace`。
- **输入来源**：`argv=None` 时读取程序实际收到的命令行参数；传入列表时解析该列表，常用于测试，例如 `parse_args(["--download-only"])`。
- **常见转换**：`type=Path` 把路径文字转成 `Path`；`type=date.fromisoformat` 把 `YYYY-MM-DD` 转成日期对象；`type=int` 转成整数。格式不合要求时，`argparse` 会报告参数错误。
- **开关写法**：`action="store_true"` 表示用户写了该选项时属性为 `True`，没写时为 `False`，例如 `--show-browser`。

### 2. `hashlib.sha256()` / `.update(chunk)` / `.hexdigest()`（分块计算 SHA-256 指纹）
- **首次提问出处**：`official_report_cache.py` L36–40
- **三步固定套路**：
  1. `digest = hashlib.sha256()`：创建一个空的 SHA-256 指纹计算器对象。
  2. `digest.update(chunk)`：往计算器里分批“喂”入二进制字节块（喂 10 次 1 MB 和一次性喂 10 MB，算出的最终指纹完全相同）。
  3. `digest.hexdigest()`：完成封口计算，输出人类可读、可写入 JSON 的 **64 位十六进制字符串**（`0-9` 与 `a-f`）。


---

## 五、字典与表达式

### 1. 嵌套字典推导式（周图城市日值）

- **提问出处**：`generate_weekly_charts.py` L1670–1679，`_read_city_daily_snapshot()`（业务基准 `c2cc171`）。
- `payload.get("records", {})`：有该键则返回其值，缺键才使用空字典；已有值为 None 时不会改成空字典。
- `.items()`：遍历字典的 (键, 值) 对；`for city, city_rows in ...` 将一对数据分别赋给两个变量。
- `{键表达式: 值表达式 for 变量 in 可迭代对象}` 是字典推导式；先从 for 取出当前元素，再计算该元素的键和值。嵌套推导式的外层每取一个城市，就完整执行该城市的内层日期循环。
- 原转换逻辑的等价普通循环：

~~~python
daily = {}
for city, city_rows in payload.get("records", {}).items():
    daily[city] = {}
    for day, values in city_rows.items():
        daily[city][date.fromisoformat(day)] = dict(values)
~~~

- `date.fromisoformat("2026-09-01")` 把 ISO 日期字符串变为 `date(2026, 9, 1)` 对象；`dict(values)` 对已有字典创建浅拷贝（原实现也允许合法键值对序列转换成字典）。不要把直接赋值误称为完全等价：直接赋值会复用原对象。
- `daily[city][日期]`：先取得该城市对应的内层字典，再以日期为键存值。先初始化 `daily[city] = {}`，才能在里面添加日期。
- 工程取舍：普通循环更便于读懂、调试并增加明确的外部输入校验；是否改动仍由设计确认决定。

### 2. 条件表达式、索引与函数返回

- **同一出处**：`generate_weekly_charts.py` L1677–1679。
- `A if 条件 else B`：条件成立取 A，否则取 B；只计算被选中的表达式。此处 `reviewed_period is not None` 判断是否存在审核区间；`[0]` 取起始日期，`[1]` 取结束日期（Python 从 0 开始索引）。
- `validate_city_daily_range(daily, start_date=start_date, end_date=raw_period[1])`：daily 为位置参数，后两个为关键字参数；等号左侧是被调用函数的形参名，右侧是本地变量或表达式。
- `return daily`：成功校验后结束当前函数，将转换后的字典返回给调用方；若校验抛异常，不执行该返回。
