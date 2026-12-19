"""兼容转发入口：实现已迁移到 jingdezhen_air.storage.county_daily。"""

import sys
from jingdezhen_air.storage import county_daily as _impl

sys.modules[__name__] = _impl
