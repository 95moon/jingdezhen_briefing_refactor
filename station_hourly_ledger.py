"""兼容转发入口：实现已迁移到 jingdezhen_air.storage.station_hourly。"""

import sys
from jingdezhen_air.storage import station_hourly as _impl

sys.modules[__name__] = _impl
