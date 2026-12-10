"""Central locations for persistent air-quality ledgers and report caches.

============================================================================
模块定位与职责（教学导读）
============================================================================

本模块集中定义整个项目"各种长期数据文件"的绝对路径，供其它模块 import 使用。
把路径集中在一个文件的好处：改目录结构时只需改这里一处，其它脚本不用动。

它不包含任何业务逻辑，只有"路径常量"和一个小函数 system_ledger_root()。

【路径分类】
  1. 系统台账（SYSTEM_LEDGER_ROOT 下）——城市/县区/四站小时等长期台账 JSON；
  2. 本地缓存（长期数据缓存 下）——每日五图 / 每周七图的官方报表缓存索引。
============================================================================
"""

from pathlib import Path


# —— 项目根目录：本文件所在目录（Path(__file__).resolve().parent 取绝对路径的父目录）——
PROJECT_ROOT = Path(__file__).resolve().parent
# —— 空气质量数据台账总目录，以及其下的"系统台账"子目录（长期 JSON 台账都放这里）——
AIR_QUALITY_DATA_ROOT = PROJECT_ROOT / "空气质量数据台账"
SYSTEM_LEDGER_ROOT = AIR_QUALITY_DATA_ROOT / "系统台账"

# —— 各类长期台账文件的完整路径（供 city_daily_ledger.py 等模块读写）——
CITY_DAILY_LEDGER_PATH = SYSTEM_LEDGER_ROOT / "所有地市日数据更新台账.json"          # 城市日值总台账
CITY_DAILY_MANUAL_OVERRIDES_PATH = SYSTEM_LEDGER_ROOT / "所有地市日数据人工确认.json"  # 城市日值人工确认值
COUNTY_DAILY_LEDGER_PATH = SYSTEM_LEDGER_ROOT / "景德镇县区日值更新台账.json"          # 县区日值台账
FOUR_STATION_HOURLY_LEDGER_PATH = SYSTEM_LEDGER_ROOT / "景德镇四国控站小时台账.json"   # 四站小时台账
STATION_DAILY_LEDGER_PATH = SYSTEM_LEDGER_ROOT / "景德镇四国控站PM2.5日均台账.json"    # 四站日均台账

# —— 官方报表缓存的根目录与索引文件（供 official_report_cache 模块复用已下载的报表）——
DAILY_LOCAL_CACHE_ROOT = PROJECT_ROOT / "长期数据缓存" / "每日五图"
WEEKLY_LOCAL_CACHE_ROOT = PROJECT_ROOT / "长期数据缓存" / "每周七图"
DAILY_OFFICIAL_CACHE_INDEX_PATH = DAILY_LOCAL_CACHE_ROOT / "官方报表缓存索引.json"
WEEKLY_OFFICIAL_CACHE_INDEX_PATH = WEEKLY_LOCAL_CACHE_ROOT / "官方报表缓存索引.json"


# [BEGINNER-GUIDE] 函数 system_ledger_root()
# 作用：给定任意项目根目录，返回它下面的"系统台账"目录路径。
#       之所以做成函数而非固定常量，是因为有些脚本可能从别的项目根（非本项目）调用，
#       需要按传入的 project_dir 动态计算，而不是写死到本文件的 PROJECT_ROOT。
# 谁调用：city_daily_ledger.py 的 export_excel_view（导出 Excel 时定位县区台账等文件）。
# 输入：project_dir 项目根目录（Path）。
# 返回结果：{project_dir}/空气质量数据台账/系统台账 的路径。
def system_ledger_root(project_dir: Path) -> Path:
    """Return the centralized machine-ledger directory for another project root."""
    return project_dir.resolve() / "空气质量数据台账" / "系统台账"
