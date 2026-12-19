"""兼容转发入口：实现已迁移到 jingdezhen_air.storage.official_validators。"""

import sys
from jingdezhen_air.storage import official_validators as _impl

sys.modules[__name__] = _impl
