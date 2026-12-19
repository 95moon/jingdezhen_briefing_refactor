"""兼容转发入口：实现已迁移到 jingdezhen_air.storage.official_cache。"""

import sys
from jingdezhen_air.storage import official_cache as _impl

sys.modules[__name__] = _impl
