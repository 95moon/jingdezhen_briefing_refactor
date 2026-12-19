"""兼容入口：实现已迁移到 jingdezhen_air.common.output_directory。"""

import sys
from jingdezhen_air.common import output_directory as _impl

if __name__ == "__main__":
    raise SystemExit(_impl.main())

sys.modules[__name__] = _impl
