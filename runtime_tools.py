"""兼容转发入口：实现已迁移到 jingdezhen_air.common.runtime_tools。"""

import sys
from jingdezhen_air.common import runtime_tools as _impl

sys.modules[__name__] = _impl
