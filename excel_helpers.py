"""兼容转发入口：实现已迁移到 jingdezhen_air.common.excel_io。"""

import sys
from jingdezhen_air.common import excel_io as _impl

sys.modules[__name__] = _impl
