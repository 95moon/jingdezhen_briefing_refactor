"""兼容转发入口：实现已迁移到 jingdezhen_air.storage.station_daily。"""

import sys
from jingdezhen_air.storage import station_daily as _impl

sys.modules[__name__] = _impl
