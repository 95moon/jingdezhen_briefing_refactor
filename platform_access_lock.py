"""兼容转发入口：实现已迁移到 jingdezhen_air.portal.access_lock。"""

import sys
from jingdezhen_air.portal import access_lock as _impl

sys.modules[__name__] = _impl
