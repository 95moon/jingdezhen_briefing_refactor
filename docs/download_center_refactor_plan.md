# `download_center.py` 局部重构设计方案（5 步学习与分步实施版）

> **目标定位**：以软件工程学习为主要目标，将 [download_center.py](../download_center.py)（当前 236 行）的命名规范化、常量收口、数据交接优化、职责拆分与入口编排拆解为 **5 个彼此解耦、可独立实施、独立审查、独立测试的渐进步骤**。  
> **前置基线**：全项目研究与闭环复核已通过验收（见 [INDEPENDENT_REVIEW.md](../INDEPENDENT_REVIEW.md) 第七节），当前版本以 [PROJECT_PROGRESS.md](../PROJECT_PROGRESS.md) 为准。  
> **实施约定**：本轮仅确认设计与实施顺序，**暂不修改任何业务源码与测试**；后续由 Neon 按 Step 1 → Step 5 逐一实施，每步完成后提交测试证据并由用户审查验收后再进入下一步。  
> **参考规范**：[docs/python_function_design_standard.md](python_function_design_standard.md)（v2.1 审查修订版）。

---

## 一、现状与外部契约红线

### 1. 修改前模块结构（236 行，7 个顶层函数 + 1 个嵌套闭包）

```text
download_center.py (L1-236)
├── 导入与常量 (L1-21)            # L7 `import sys` 未使用；退出码 2/3、任务名与 `labels[:3]` 散落在函数体
├── ask_report_date() (L24)       # L1 交互：循环询问汇报日期
├── environment() (L35)           # L5 纯辅助：复制环境变量并设置 PYTHONUTF8=1（纯名词命名）
├── commands(report_date) (L41)   # L3 纯组装：生成 4 个子进程命令行映射（纯名词命名）
├── run_visible(label, cmd) (L91) # L5 执行：前台运行单个命令并返回退出码
├── run_parallel(report_date) (L101-188)  # L2 编排：88 行混合建目录、3线程并发+1前台、串行重试、两轮打印
│   └── run_logged(label) (L114)          # 嵌套闭包：捕获外层变量并从子线程直接改写 `first_results`
├── show_menu() (L191)            # L1 交互：展示主菜单
└── main() (L210-233)             # L1 入口：选 "5" 时 L223 白算一次 commands()；菜单映射内联硬编码
```

### 2. 跨文件调用方与测试 Mock 契约

全仓检索（`.py` / `.bat` / `.ps1` / `tests/`）确认外部引用如下：

| 引用位置 | 引用方式 | 绑定符号与约束 |
| :--- | :--- | :--- |
| [briefing_launcher.py:536](../briefing_launcher.py#L536) | `run_python("-X", "utf8", "download_center.py")` | 仅依赖脚本路径与交互入口 `main()` |
| [tools/MAINTENANCE.bat:49](../tools/MAINTENANCE.bat#L49) | `"%PY%" -X utf8 download_center.py` | 同上 |
| [tests/test_download_center.py](../tests/test_download_center.py) | `import download_center` | 直接调用 `commands()`、`run_parallel()`；`patch.object` 拦截 `LOG_ROOT`、`subprocess.run`、`run_visible`；通过 `threading.Barrier(3, timeout=2)` 验证 3 个空气任务**真并发启动**；断言 `"噪声数据"` 与 `"{label}串行重试"` 标签 |
| [tests/test_platform_download_scheduling.py:152-156](../tests/test_platform_download_scheduling.py#L152-L156) | `import download_center` | `patch.object` 拦截 `LOG_ROOT`、`commands`、`run_visible`；调用 `run_parallel()` |

> **关键认知（Step 1 学习重点）**：`tests/test_platform_download_scheduling.py:153` 是通过 `patch.object(download_center, "commands", ...)` 在测试运行时动态替换模块属性的。因此改名 `commands()` → `build_commands()` 时，**必须同步修改调用方与全部测试文件中的符号引用**，不可只改生产代码或仅留一个不被 `run_parallel()` 调用的别名。

---

## 二、总体设计原则（避免形式主义拆分）

1. **只保留“保留/修改有明确工程收益”的变动**：
   - 保留 `ask_report_date()`、`run_visible()`、`run_parallel()`、`show_menu()`、`main()` 这 5 个命名已符合规范且语义清晰的函数。
   - 仅将纯名词 `environment()` 改为 `build_subprocess_env()`、纯名词 `commands()` 同步改为 `build_commands()`。
2. **不为了减少代码行数而拆出碎小函数**：
   - 原先曾考虑的 `_create_parallel_log_dir`（仅 4 行路径拼接+`mkdir`）和独立的 `_print_first_round_summary`（仅 5 行循环打印）属于过细切分，**不单独拆出**，保持在所属阶段内直接阅读更连贯。
   - `run_parallel()` 只围绕**真正独立的职责边界**拆出 3 个高内聚单元：
     1. `_run_logged(...) -> int`（单个子进程日志化执行，消除闭包共享状态）
     2. `_run_first_round_parallel(...) -> dict[str, int]`（第一轮 3 并发 + 1 前台调度与首轮结果汇报）
     3. `_retry_failed_tasks(...) -> dict[str, int]`（失败项串行兜底重试）
     加上 1 个纯展示辅助 `_print_final_summary(...)`（将 10+ 行的最终对比汇总与退出码计算分离，使主线流程一目了然）。
   - 不引入 `argparse` 伪 CLI，也不为 4 个 `{任务名: 退出码}` 整数额外包装 `@dataclass`。

---

## 三、五步渐进实施方案（每步可独立实施、审查与测试）

```text
Step 1: 函数命名规范化（build_commands / build_subprocess_env + 同步更新调用方与测试）
   ↓
Step 2: 任务常量与退出码规范化（消除魔法数字 2/3、labels[:3] 切片与重复菜单映射）
   ↓
Step 3: 函数参数、返回值与数据交接优化（消除闭包改外层字典；显式参数/返回值与并发机制升级评估）
   ↓
Step 4: run_parallel() 职责拆分（拆出第一轮并发、串行兜底与最终汇总三个内聚阶段）
   ↓
Step 5: main() 流程编排优化（抽出 _dispatch_menu_choice，消除选 "5" 时的冗余调用）
```

---

### Step 1：函数命名规范化（含跨文件 Mock 同步修改）

- **学习目标**：掌握“公开/被测试函数改名时的全仓检索、调用方同步与 `patch.object` 测试联动更新”流程。
- **修改范围**：
  - [download_center.py](../download_center.py)：
    - `environment() -> dict[str, str]` 改名为 **`build_subprocess_env() -> dict[str, str]`**
    - `commands(report_date: date) -> dict[str, list[str]]` 改名为 **`build_commands(report_date: date) -> dict[str, list[str]]`**
    - 同步更新模块内部对两者的全部调用点（`run_visible`、`run_parallel`、`main`）
  - [tests/test_download_center.py:73-77](../tests/test_download_center.py#L73-L77)：更新 docstring 与 `download_center.build_commands(date(2026, 9, 10))`
  - [tests/test_platform_download_scheduling.py:153](../tests/test_platform_download_scheduling.py#L153)：更新 `patch.object(download_center, "build_commands", return_value=command_map)`
- **修改必要性**：消除 `commands`/`environment` 两个纯名词函数名，使其符合 `build_*`（纯内存组装）规范；同时完整演练“改名不仅改 `def` 和生产调用，还必须同步覆盖测试中字符串形式的 Mock 目标”。
- **不做的事**：本步不改函数体逻辑、不引入新常量、不拆分 `run_parallel()`。
- **独立测试与验收标准**：
  1. 运行全仓检索确认 `download_center.py` 与两个测试文件中不再残留旧函数调用/Mock：
     ```powershell
     Select-String -Path 'download_center.py', 'tests\test_download_center.py', 'tests\test_platform_download_scheduling.py' -Pattern '\b(commands|environment)\b'
     ```
  2. 运行既有并发与调度测试全部通过：
     ```powershell
     .\.venv\Scripts\python.exe -m unittest tests.test_download_center tests.test_platform_access_lock tests.test_platform_download_scheduling -v
     ```

---

### Step 2：任务常量与退出码规范化

- **学习目标**：掌握“单一事实来源（Single Source of Truth）”原则，用明确语义常量消除魔法数字和脆弱切片。
- **修改范围**（仅限 [download_center.py](../download_center.py)）：
  1. 清理未使用的 `import sys`（L7）。
  2. 在模块顶部定义：
     ```python
     EXIT_OK = 0
     EXIT_ENV_NOT_READY = 2
     EXIT_TASK_FAILED = 3

     AIR_TASK_LABELS = ("简报", "每日图表", "每周图表")
     NOISE_TASK_LABEL = "噪声"
     ALL_TASK_LABELS = (*AIR_TASK_LABELS, NOISE_TASK_LABEL)
     MENU_TASK_LABELS = {
         "1": "简报",
         "2": "每日图表",
         "3": "每周图表",
         "4": "噪声",
     }
     ```
  3. 替换函数体内的魔法字面量：
     - `run_parallel()`：用 `AIR_TASK_LABELS` 替代 `labels[:3]`，用 `NOISE_TASK_LABEL` 替代 `"噪声"`，用 `ALL_TASK_LABELS` 替代局部 `labels = (...)`，用 `EXIT_OK` / `EXIT_TASK_FAILED` 替代散落 6 处的 `0` / `3`。
     - `main()`：用 `EXIT_ENV_NOT_READY`、`EXIT_OK`、`MENU_TASK_LABELS` 替代硬编码的 `2`、`0` 和局部选择字典。
- **修改必要性**：
  - `labels[:3]` 是隐式位置假设，一旦未来增减任务或调整顺序就会把噪声任务错误放进后台线程或漏掉空气任务；
  - 四处重复写 `3` 和任务名元组会增加后续维护漂移风险。
- **不做的事**：本步不改函数签名、不改 `run_logged` 闭包结构、不引入 `ThreadPoolExecutor`。
- **独立测试与验收标准**：
  - 运行原有测试集全通过；可补充 1 个单元测试断言 `build_subprocess_env()` 返回含 `PYTHONUTF8="1"` 的副本且不修改全局 `os.environ`（或验证 `main()` 在 `PYTHON` 缺失时返回 `EXIT_ENV_NOT_READY` = `2`）。

---

### Step 3：函数参数、返回值与数据交接优化（含并发机制说明）

- **学习目标**：理解为什么“闭包从多线程隐式改写外层字典”不利于可读性与异常安全，学习“显式传参 + 通过返回值交接数据”的工程方法。
- **修改范围**（仅限 [download_center.py](../download_center.py) 及新增 `tests/test_download_center.py` 单元测试）：
  1. 将 `run_parallel()` 内的嵌套闭包 `run_logged(label: str) -> None` 提升为模块顶层私有函数：
     ```python
     def _run_logged(label: str, command: list[str], *, log_dir: Path) -> int:
     ```
     - **显式参数**：接收任务名 `label`、命令列表 `command` 和仅限关键字参数 `log_dir: Path`（不再隐式捕获外层 `command_map` 和 `run_log`）。
     - **显式返回值**：返回子进程 `returncode`（`int`）；若 `subprocess.run` 抛出启动异常，写 `第一轮_{label}.log` 后返回 `EXIT_TASK_FAILED`（`3`），**不再原地改写外层 `first_results` 字典**。
  2. 在 `run_parallel()` 中，将第一轮 3 个空气任务的执行器由 `threading.Thread` 调整为 `concurrent.futures.ThreadPoolExecutor`：
     ```python
     first_results: dict[str, int] = {}
     with ThreadPoolExecutor(
         max_workers=len(AIR_TASK_LABELS),
         thread_name_prefix="download",
     ) as executor:
         future_to_label = {
             executor.submit(
                 _run_logged,
                 label,
                 command_map[label],
                 log_dir=run_log,
             ): label
             for label in AIR_TASK_LABELS
         }
         first_results[NOISE_TASK_LABEL] = run_visible(
             "噪声数据",
             command_map[NOISE_TASK_LABEL],
         )
         for future, label in future_to_label.items():
             first_results[label] = future.result()
     ```

#### 重点专项说明：调整线程池与并发机制的必要性及行为兼容性

| 评估维度 | 原 `threading.Thread` + 闭包改字典 | 调整后 `ThreadPoolExecutor` + `_run_logged -> int` |
| :--- | :--- | :--- |
| **为何必须调整（必要性）** | `threading.Thread.run()` **无法向调用方直接返回函数返回值**；若保留 `threading.Thread`，即便把 `run_logged` 拆出去，仍不得不再套一层共享队列或闭包字典，无法实现真正的“通过返回值交接数据” | `Future` 天然承载跨线程返回值（`future.result() -> int`）与异常传播，使 `_run_logged` 成为完全独立、不依赖任何共享可变状态的可测函数；同时与同仓 `briefing_launcher.py`、`daily_briefing_lite.py` 并发风格统一 |
| **异常与资源安全改进** | 若主线程 `run_visible("噪声数据", ...)` 抛出未捕获异常（如 `KeyboardInterrupt`），后续 `for worker in air_workers: worker.join()` 不会执行，后台线程可能孤立残留 | `with ThreadPoolExecutor(...)` 退出作用域时（无论正常或异常）自动执行 `shutdown(wait=True)`，确保后台工作线程一定会等待回收完毕 |
| **真并发行为兼容性（关键）** | 3 个线程 `start()` 后主线程跑 `run_visible("噪声数据")` | `max_workers=len(AIR_TASK_LABELS)`（精确为 `3`）且 3 个任务在 `run_visible` 之前全部 `submit()`，3 条工作线程**同样立即并行启动**；`tests/test_download_center.py:16` 的 `threading.Barrier(3, timeout=2)` 与 `tests/test_platform_download_scheduling.py` 的锁并发验证完全兼容 |
| **Mock 与日志行为兼容性** | 调 `download_center.subprocess.run(..., env=...)`、写 `第一轮_{label}.log` | `_run_logged` 内部仍通过 `download_center.subprocess.run(..., env=build_subprocess_env())` 执行、写入同名日志文件，并捕获所有启动异常返回 `EXIT_TASK_FAILED`；现有测试所有 `patch.object` 切点零变化 |
| **线程名差异说明（已核实）** | 线程名为 `download-简报` 等 | `thread_name_prefix="download"` 下线程名为 `download_0`..`download_2`；全仓代码与测试均未读取线程名，无行为影响 |

- **独立测试与验收标准**：
  1. 运行既有测试（重点确认 `test_air_downloaders_start_in_parallel` 的 `Barrier(3)` 一次通过）。
  2. 为 `_run_logged` 补写独立单元测试（例如：`subprocess.run` 正常返回与抛 `OSError` 时正确写日志并返回 `3`），证明其已可脱离 `run_parallel()` 单独被测试。

---

### Step 4：`run_parallel()` 的职责拆分

- **学习目标**：学会区分“高层流程编排”与“底层阶段执行/控制台展示”，按业务阶段拆分高内聚函数（而非机械按行数切片）。
- **修改范围**（仅限 [download_center.py](../download_center.py)）：
  将 `run_parallel()` 中剩余的阶段逻辑拆为以下 3 个内聚辅助函数：
  1. **`_run_first_round_parallel(command_map: dict[str, list[str]], *, log_dir: Path) -> dict[str, int]`**  
     职责：执行第一轮并发下载（3 空气并发 + 1 噪声前台），并紧接着打印第一轮结果清单，返回 `first_results`。
  2. **`_retry_failed_tasks(command_map: dict[str, list[str]], first_results: dict[str, int]) -> dict[str, int]`**  
     职责：根据 `first_results` 筛出失败项，按 `ALL_TASK_LABELS` 顺序逐个调用 `run_visible(f"{label}串行重试", ...)`，构造并返回新的 `final_results`（不原地篡改 `first_results`，保留第一轮状态用于终报对比）。
  3. **`_print_final_summary(*, first_results: dict[str, int], final_results: dict[str, int], log_dir: Path) -> None`**  
     职责：纯控制台输出最终结果对比与日志目录位置（含 2 个同类型 `dict` 参数，使用 `*` 强制关键字传参防错）。
- **拆分后 `run_parallel(report_date: date) -> int` 的骨架（约 14 行，自顶向下可读）**：
  ```python
  def run_parallel(report_date: date) -> int:
      """Run every business downloader in parallel, then retry failures serially."""
      command_map = build_commands(report_date)
      run_log = (
          LOG_ROOT
          / report_date.isoformat()
          / datetime.now().strftime("%Y%m%d_%H%M%S")
      )
      run_log.mkdir(parents=True, exist_ok=False)

      first_results = _run_first_round_parallel(command_map, log_dir=run_log)
      final_results = _retry_failed_tasks(command_map, first_results)
      _print_final_summary(
          first_results=first_results,
          final_results=final_results,
          log_dir=run_log,
      )
      return (
          EXIT_OK
          if all(final_results.get(label, EXIT_TASK_FAILED) == EXIT_OK for label in ALL_TASK_LABELS)
          else EXIT_TASK_FAILED
      )
  ```
- **独立测试与验收标准**：
  - 既有 `DownloadCenterParallelTests` 与 `FormalSchedulingTests` 全部通过；
  - 可补充针对 `_retry_failed_tasks` 的单元测试：验证全部成功时不调用 `run_visible` 且返回副本、部分失败时仅按顺序重试失败项且不修改入参 `first_results`。

---

### Step 5：`main()` 流程编排优化

- **学习目标**：识别入口函数中的“无效/重复计算”，将“菜单循环交互”与“业务选项分发”解耦以提升可测性。
- **修改范围**（仅限 [download_center.py](../download_center.py) 及新增单元测试）：
  1. 提取单次分发函数并统一处理菜单编号魔法字符串（如 `"0"`、`MENU_PARALLEL_CHOICE = "5"` 等）：
     ```python
     def _dispatch_menu_choice(choice: str, report_date: date) -> int:
         if choice == "5":
             return run_parallel(report_date)
         label = MENU_TASK_LABELS[choice]
         command_map = build_commands(report_date)
         return run_visible(label, command_map[label])
     ```
  2. `main()` 循环体内用 `_dispatch_menu_choice(choice, report_date)` 替换原有 `command_map = build_commands(report_date)` + `if/else` 分支。
- **修改必要性**：
  - 原 `main()` 在选择 `"5"` 时先调一次 `build_commands(report_date)` 却完全不用，随后 `run_parallel(report_date)` 又调第二次，浪费且令人困惑；
  - 分离 `_dispatch_menu_choice` 后，无需模拟 `while True` / `input()` 循环即可直接单测菜单各选项的分发路径。
- **独立测试与验收标准**：
  - 为 `_dispatch_menu_choice` 新增 2 个测试（选 `"1"~"4"` 走 `run_visible` 且不调 `run_parallel`；选 `"5"` 时 `build_commands` 仅被调用 **1 次**而非 2 次）；
  - 为 `main()` 新增 1 个测试（`PYTHON` 不存在时直接返回 `EXIT_ENV_NOT_READY` = `2`）；
  - 全套离线测试通过。

---

## 四、重构前后完整函数结构与调用关系总览

### 1. 修改前 vs 修改后函数清单对照

| 层次 | 修改前函数 | 修改后函数（全部步完成后） | 变化说明 |
| :---: | :--- | :--- | :--- |
| L1 | `ask_report_date()` | `ask_report_date()` | 保留 |
| L1 | `show_menu()` | `show_menu()` | 保留 |
| L1 | `main()` | `main()` + `_dispatch_menu_choice()` | 消除重复调 `build_commands()`，分离单次分发 |
| L2 | `run_parallel()`（88 行） | `run_parallel()`（~14 行） | 仅保留主干编排 |
| L2 | `run_parallel → run_logged`（闭包） | 拆为 `_run_first_round_parallel()`、`_retry_failed_tasks()`、`_print_final_summary()` | 消除 88 行大函数，各阶段数据通过返回值单向传递 |
| L3 | `commands()` | `build_commands()` | 规范为 `build_*` 并同步更新 2 个测试文件 |
| L5 | `environment()` | `build_subprocess_env()` | 规范为 `build_*` |
| L5 | `run_visible()` | `run_visible()` | 保留 |
| L5 | *(原嵌套闭包)* | `_run_logged()` | 提升为顶层私有函数，显式传参并返回 `int` |

### 2. 全部 5 步完成后模块调用关系图

```mermaid
flowchart TD
    subgraph L1["L1 交互入口层"]
        MAIN["main() -> int"] --> MENU["show_menu() -> None"]
        MAIN --> ASK["ask_report_date() -> date"]
        MAIN --> DISP["_dispatch_menu_choice(choice, report_date) -> int"]
    end

    subgraph L2["L2 流程编排层"]
        DISP -->|"choice == '5'"| PAR["run_parallel(report_date) -> int"]
        PAR --> R1["_run_first_round_parallel(command_map, log_dir=...) -> dict[str, int]"]
        PAR --> R2["_retry_failed_tasks(command_map, first_results) -> dict[str, int]"]
        PAR --> PF["_print_final_summary(first_results=..., final_results=..., log_dir=...) -> None"]
    end

    subgraph L3["L3 纯组装层"]
        DISP -->|"choice in 1..4"| CMD["build_commands(report_date) -> dict[str, list[str]]"]
        PAR --> CMD
    end

    subgraph L5["L5 外部进程与环境层"]
        DISP -->|"choice in 1..4"| VIS["run_visible(label, command) -> int"]
        R1 -.->|"ThreadPoolExecutor(max_workers=3)"| LOGGED["_run_logged(label, command, log_dir=...) -> int"]
        R1 -->|"主线程前台"| VIS
        R2 -->|"失败项串行"| VIS
        LOGGED --> ENV["build_subprocess_env() -> dict[str, str]"]
        VIS --> ENV
    end
```

---

## 五、可追踪分批实施清单（Batch 1–Batch 5）

| 批次 | 修改目标 | 涉及文件与函数 | 前置依赖 | 测试方法 | 验收条件 | 状态 |
| :---: | :--- | :--- | :--- | :--- | :--- | :---: |
| **Batch 1** | 函数命名规范化（`commands` → `build_commands`、`environment` → `build_subprocess_env`），同步更新调用方与测试 Mock | `download_center.py`（`environment`、`commands`、`run_visible`、`run_parallel`、`main`）；`tests/test_download_center.py`；`tests/test_platform_download_scheduling.py` | 全项目研究验收通过（已完成） | `Select-String` 检查旧名残留 + `unittest` 3 个关联测试文件（14 用例） | 零旧函数名调用/Mock 残留；14 个既有用例全通过；未改逻辑与常量 | `[x] 已验收` |
| **Batch 2** | 清理未用 `import sys`，提取退出码与任务清单常量，消除 `labels[:3]` 魔法切片 | `download_center.py`（模块常量、`run_parallel`、`main`）；可选 `tests/test_download_center.py` | **Batch 1** 已验收 | `unittest` 3 个关联测试文件 + 新增常量/环境变量不污染全局测试 | 无未用导入与 `labels[:3]` 切片；所有测试全通过；不引入并发改动 | `[x] 已验收` |
| **Batch 3** | 数据交接优化：将闭包 `run_logged` 提升为 `_run_logged -> int`，第一轮并发切换为 `ThreadPoolExecutor` 显式回收返回值 | `download_center.py`（`_run_logged`、`run_parallel`）；`tests/test_download_center.py` | **Batch 2** 已验收 | `unittest` 3 个关联测试文件（含 `Barrier(3)` 真并发测试）+ 新增 `_run_logged` 异常写日志返 `3` 单测 | 消除跨线程闭包改外层字典；3 并发行为及日志完全兼容；新增与既有测试全通过 | `[x] 已验收` |
| **Batch 4** | `run_parallel()` 职责拆分：按阶段拆为 `_run_first_round_parallel`、`_retry_failed_tasks`、`_print_final_summary` | `download_center.py`（`run_parallel` 及 3 个新增内部辅助）；`tests/test_download_center.py` | **Batch 3** 已验收 | `unittest` 3 个关联测试文件 + 新增 `_retry_failed_tasks` 不篡改 `first_results` 与仅重试失败项单测 | `run_parallel` 主线清晰；`first_results` 与 `final_results` 隔离；全部测试全通过 | `[ ] 待实施` |
| **Batch 5** | `main()` 流程编排优化：抽 `_dispatch_menu_choice()`，消除选 `"5"` 时重复调用 `build_commands()`，并**统一处理菜单编号的魔法字符串** | `download_center.py`（`_dispatch_menu_choice`、`main`、菜单常量）；`tests/test_download_center.py` | **Batch 4** 已验收 | `unittest` 3 个关联测试文件 + 新增选 `"5"` 时 `build_commands` 仅调 1 次、单选走 `run_visible`、缺解释器返 `2` 单测 | 选 `"5"` 不再冗余构造命令映射、无残留菜单编号魔法字符串；新增与全量关联测试全通过；按需刷新 `docs/FUNCTION_INDEX.md` 与 `FUNCTION_MAP.md` | `[ ] 待实施` |

> **后续专项规划**：Batch 1–5 全部完成后，开展**防御性设计与代码简化专项**。

## 六、每步交接与验收检查清单（供后续 Neon 实施与用户审查）

每完成一个 Step，按以下固定清单核验后再推进下一步：
1. **改动边界**：仅修改当前 Step 约定的文件与函数，未提前混入后续 Step 的改动。
2. **行为与测试**：运行 `tests.test_download_center`、`tests.test_platform_access_lock`、`tests.test_platform_download_scheduling` 全部通过（且无真实网络/登录操作）。
3. **增量测试**：对应 Step 新增的单元测试先验证保护目标、确认通过。
4. **文档同步**：待 Step 1–5 全部完成后，再按需运行 `python tools/generate_function_map.py --index-out docs/FUNCTION_INDEX.md` 同步索引与 `FUNCTION_MAP.md` 中 `download_center.py` 的调用表。
