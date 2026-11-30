#!/usr/bin/env python3
"""
路径设置工具（旧版兼容脚本）。

注意：本脚本只影响它自己这个进程的 ``sys.path``，无法改变调用它的终端环境。
未安装本包时，直接运行 ``src`` 下的脚本即可——Python 会自动把脚本所在目录
加入 ``sys.path``，因此通常不需要这个文件。
"""

import os
import sys

def setup_path():
    """设置Python路径，确保所有模块可以正确导入"""
    current_dir = os.path.dirname(os.path.abspath(__file__))
    src_dir = os.path.join(current_dir, 'src')

    # 添加src目录到Python路径
    if src_dir not in sys.path:
        sys.path.insert(0, src_dir)

    print(f"已添加路径: {src_dir}")
    return src_dir

if __name__ == "__main__":
    setup_path()
    print("路径设置完成（仅对当前进程有效；直接运行 src 下的脚本即可）")