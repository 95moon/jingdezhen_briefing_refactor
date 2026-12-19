"""兼容入口：实现已迁移到 jingdezhen_forecast.system。"""

import sys
from jingdezhen_forecast import system as _impl

if __name__ == "__main__":
    raise SystemExit(_impl.main())

sys.modules[__name__] = _impl
