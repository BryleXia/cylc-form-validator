"""确保项目 src 目录在 sys.path 中，供未安装时直接运行工具脚本。"""

import sys
from pathlib import Path

_TOOL_DIR = Path(__file__).resolve().parent
_SRC_DIR = _TOOL_DIR.parent / "src"

if str(_SRC_DIR) not in sys.path:
    sys.path.insert(0, str(_SRC_DIR))
