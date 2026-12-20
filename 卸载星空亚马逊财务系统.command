#!/bin/bash
set -u

APP_ROOT="$HOME/Applications/星空亚马逊财务系统"
PID_FILE="$APP_ROOT/finance-server/logs/server.pid"
DESKTOP_ALIAS="$HOME/Desktop/星空亚马逊财务系统"
DESKTOP_APP="$HOME/Desktop/星空亚马逊财务系统.app"

if [ -f "$PID_FILE" ]; then
  PID="$(cat "$PID_FILE" 2>/dev/null || true)"
  if [ -n "$PID" ]; then
    kill "$PID" >/dev/null 2>&1 || true
  fi
fi

rm -rf "$APP_ROOT"
rm -f "$DESKTOP_ALIAS" "$DESKTOP_ALIAS.alias" "$DESKTOP_APP"

echo "星空亚马逊财务系统已从 Applications 和桌面移除。"
read -r -p "按回车键关闭窗口..."
