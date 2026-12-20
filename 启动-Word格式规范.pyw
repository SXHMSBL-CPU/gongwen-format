#!/usr/bin/env pythonw
# -*- coding: utf-8 -*-
"""双击启动入口（.pyw 由 pythonw 执行，不显示黑色控制台窗口）。

等价于双击 gui.py，单独放一个入口便于在文件管理器里识别。
"""

import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))

import gui  # noqa: E402

if __name__ == "__main__":
    raise SystemExit(gui.main())
