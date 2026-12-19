"""兼容入口：实现已迁移到 jingdezhen_air.workflows.weekly_charts。"""

import sys
from jingdezhen_air.workflows import weekly_charts as _impl

if __name__ == "__main__":
    raise SystemExit(_impl.main())

sys.modules[__name__] = _impl
