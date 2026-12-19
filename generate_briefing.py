"""兼容入口：实现已迁移到 jingdezhen_air.workflows.briefing。"""

import sys
from jingdezhen_air.workflows import briefing as _impl

if __name__ == "__main__":
    raise SystemExit(_impl.main())

sys.modules[__name__] = _impl
