"""兼容入口：实现已迁移到 jingdezhen_air.workflows.download_center。"""

import sys
from jingdezhen_air.workflows import download_center as _impl

if __name__ == "__main__":
    raise SystemExit(_impl.main())

sys.modules[__name__] = _impl
