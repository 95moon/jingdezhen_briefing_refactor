# 导读：集中定义空气质量长期台账与官方报表缓存的公共文件路径配置。
"""集中定义空气质量长期台账与官方报表缓存的路径配置。"""

from pathlib import Path


PROJECT_ROOT = Path(__file__).resolve().parents[2]
AIR_QUALITY_DATA_ROOT = PROJECT_ROOT / "空气质量数据台账"
SYSTEM_LEDGER_ROOT = AIR_QUALITY_DATA_ROOT / "系统台账"

CITY_DAILY_LEDGER_PATH = SYSTEM_LEDGER_ROOT / "所有地市日数据更新台账.json"
CITY_DAILY_MANUAL_OVERRIDES_PATH = SYSTEM_LEDGER_ROOT / "所有地市日数据人工确认.json"
COUNTY_DAILY_LEDGER_PATH = SYSTEM_LEDGER_ROOT / "景德镇县区日值更新台账.json"
FOUR_STATION_HOURLY_LEDGER_PATH = SYSTEM_LEDGER_ROOT / "景德镇四国控站小时台账.json"
STATION_DAILY_LEDGER_PATH = SYSTEM_LEDGER_ROOT / "景德镇四国控站PM2.5日均台账.json"

DAILY_LOCAL_CACHE_ROOT = PROJECT_ROOT / "长期数据缓存" / "每日五图"
WEEKLY_LOCAL_CACHE_ROOT = PROJECT_ROOT / "长期数据缓存" / "每周七图"
DAILY_OFFICIAL_CACHE_INDEX_PATH = DAILY_LOCAL_CACHE_ROOT / "官方报表缓存索引.json"
WEEKLY_OFFICIAL_CACHE_INDEX_PATH = WEEKLY_LOCAL_CACHE_ROOT / "官方报表缓存索引.json"


# ── 系统台账根目录。注释说明调用方拼接哪些实际台账名 ──
def system_ledger_root(project_dir: Path) -> Path:
    """按传入的 project_dir 解析系统台账目录，供外部项目根目录调用。"""
    return project_dir.resolve() / "空气质量数据台账" / "系统台账"
