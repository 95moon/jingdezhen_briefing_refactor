"""集中定义空气质量长期台账与官方报表缓存的公共路径常量。

多个任务需要读写同一份历史数据。查找台账或报表缓存时，从这里的路径常量追到 system_ledger_root()。
"""

# 标准库
from pathlib import Path

# ── 1/3 项目与台账基础目录（parents[0]=config, [1]=jingdezhen_air, [2]=仓库根目录） ──
PROJECT_ROOT = Path(__file__).resolve().parents[2]
AIR_QUALITY_DATA_ROOT = PROJECT_ROOT / "空气质量数据台账"
SYSTEM_LEDGER_ROOT = AIR_QUALITY_DATA_ROOT / "系统台账"

# ── 2/3 五本长期系统台账 JSON（供简报、每日五图、每周七图共用读写） ──
CITY_DAILY_LEDGER_PATH = SYSTEM_LEDGER_ROOT / "所有地市日数据更新台账.json"           # 全省11市每日污染物浓度与审核状态
CITY_DAILY_MANUAL_OVERRIDES_PATH = SYSTEM_LEDGER_ROOT / "所有地市日数据人工确认.json"  # 从年度Excel导入的人工手改确认值
COUNTY_DAILY_LEDGER_PATH = SYSTEM_LEDGER_ROOT / "景德镇县区日值更新台账.json"         # 景德镇4区县每日PM2.5台账（简报与周图用）
FOUR_STATION_HOURLY_LEDGER_PATH = SYSTEM_LEDGER_ROOT / "景德镇四国控站小时台账.json"   # 景德镇4国控站小时值台账（每日五图用）
STATION_DAILY_LEDGER_PATH = SYSTEM_LEDGER_ROOT / "景德镇四国控站PM2.5日均台账.json"    # 景德镇4国控站日均值台账（每周七图用）

# ── 3/3 官方原始报表本地缓存目录与索引（避免已下载过的历史报表重复联网） ──
DAILY_LOCAL_CACHE_ROOT = PROJECT_ROOT / "长期数据缓存" / "每日五图"
WEEKLY_LOCAL_CACHE_ROOT = PROJECT_ROOT / "长期数据缓存" / "每周七图"
DAILY_OFFICIAL_CACHE_INDEX_PATH = DAILY_LOCAL_CACHE_ROOT / "官方报表缓存索引.json"
WEEKLY_OFFICIAL_CACHE_INDEX_PATH = WEEKLY_LOCAL_CACHE_ROOT / "官方报表缓存索引.json"


def system_ledger_root(project_dir: Path) -> Path:
    """按传入的项目根目录拼出系统台账目录（单测传入临时目录时使用）。

    示例：system_ledger_root(Path("C:/temp_proj")) -> Path("C:/temp_proj/空气质量数据台账/系统台账")
    """
    return project_dir.resolve() / "空气质量数据台账" / "系统台账"
