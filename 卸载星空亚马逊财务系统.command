#!/bin/bash
set -u

APP_ROOT="$HOME/Applications/星空亚马逊财务系统"
STANDALONE_APP="$HOME/Applications/星空亚马逊财务系统.app"
PID_FILE="$APP_ROOT/finance-server/logs/server.pid"

if [ -f "$PID_FILE" ]; then
  PID="$(cat "$PID_FILE" 2>/dev/null || true)"
  if [ -n "$PID" ]; then
    kill "$PID" >/dev/null 2>&1 || true
    sleep 0.3
  fi
fi

TS="$(date +%Y%m%d-%H%M%S)"
if [ -d "$APP_ROOT" ]; then
  mv "$APP_ROOT" "$HOME/.Trash/星空亚马逊财务系统-旧安装-$TS"
fi
if [ -d "$STANDALONE_APP" ]; then
  mv "$STANDALONE_APP" "$HOME/.Trash/星空亚马逊财务系统App-旧安装-$TS"
fi

for item in \
  "$HOME/Desktop/星空亚马逊财务系统" \
  "$HOME/Desktop/星空亚马逊财务系统.alias" \
  "$HOME/Desktop/星空亚马逊财务系统.app" \
  "$HOME/Desktop/启动财务系统" \
  "$HOME/Desktop/启动财务系统.app"; do
  chflags -R nouchg "$item" >/dev/null 2>&1 || true
  rm -rf "$item" >/dev/null 2>&1 || true
done

echo "星空亚马逊财务系统已从 Applications 和桌面彻底移除（原目录已移入废纸篓留存备份）。"
read -r -p "按回车键关闭窗口..."
