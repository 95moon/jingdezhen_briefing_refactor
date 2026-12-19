"""兼容转发入口：实现已迁移到 jingdezhen_air.workflows.daily_ledger_only。"""

import sys
from jingdezhen_air.workflows import daily_ledger_only as _impl

sys.modules[__name__] = _impl
