"""兼容入口：实现已迁移到 jingdezhen_forecast.backtest。"""

import sys
from jingdezhen_forecast import backtest as _impl

sys.modules[__name__] = _impl
