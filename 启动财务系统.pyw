# -*- coding: utf-8 -*-
"""Windows 桌面快捷方式无黑框入口：默认以原生独立桌面应用窗口（--app-window）启动工作台。"""

from __future__ import annotations

import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

import 启动财务系统 as launcher  # noqa: E402

if __name__ == "__main__":
    extra_args = sys.argv[1:] if len(sys.argv) > 1 else ["--app-window"]
    launcher.main(extra_args)
