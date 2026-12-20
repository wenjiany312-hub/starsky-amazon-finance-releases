#!/bin/bash
# 星空亚马逊财务系统 v2.0 · macOS 双击一键启动器
cd "$(dirname "$0")" || exit 1
if command -v python3 >/dev/null 2>&1; then
  python3 启动财务系统.py --app-window
else
  python 启动财务系统.py --app-window
fi
