"""兼容入口：实现已迁移到 jingdezhen_air.workflows.daily_charts。"""

import sys
from jingdezhen_air.workflows import daily_charts as _impl

if __name__ == "__main__":
    raise SystemExit(_impl.main())

sys.modules[__name__] = _impl
