"""批量验证工具 - 适合院团委使用（生成 TXT 报告）。

这是旧版入口的兼容封装，新用法推荐：
    python -m document_validator.batch_all <目录路径>
"""

import sys

# Windows 控制台 GBK 编码兼容
try:
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")  # type: ignore[union-attr]
    sys.stderr.reconfigure(encoding="utf-8", errors="replace")  # type: ignore[union-attr]
except Exception:  # noqa: BLE001
    pass

from document_validator.batch_all import main

if __name__ == "__main__":
    raise SystemExit(main(sys.argv[1:]))
