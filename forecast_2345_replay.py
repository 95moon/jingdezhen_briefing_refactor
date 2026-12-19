"""兼容入口：实现已迁移到 jingdezhen_forecast.replay_2345。"""

import sys
from jingdezhen_forecast import replay_2345 as _impl

if __name__ == "__main__":
    _impl.main()

sys.modules[__name__] = _impl
