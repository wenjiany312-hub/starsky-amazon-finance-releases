#!/bin/bash
# 星空亚马逊财务系统 Pro · macOS 一键环境自检与启动器
set -u
export PATH="/opt/homebrew/bin:/Library/Frameworks/Python.framework/Versions/Current/bin:/usr/local/bin:$PATH"
SCRIPT_DIR="$(cd "$(dirname "$0")" && pwd)" || exit 1
cd "$SCRIPT_DIR" || exit 1

# 自动清除浏览器下载附加的隔离属性，避免子脚本被误拦
xattr -dr com.apple.quarantine . >/dev/null 2>&1 || true

echo "========================================================"
echo "  星空亚马逊财务系统 Pro v2.0 (macOS 本地工作台)"
echo "========================================================"

PY_BIN=""
for candidate in python3 /opt/homebrew/bin/python3 /Library/Frameworks/Python.framework/Versions/Current/bin/python3 /usr/local/bin/python3; do
  if [ -x "$candidate" ] || command -v "$candidate" >/dev/null 2>&1; then
    if "$candidate" -c "import sys; raise SystemExit(0 if sys.version_info >= (3, 10) else 1)" >/dev/null 2>&1; then
      PY_BIN="$candidate"
      break
    fi
  fi
done

if [ -z "$PY_BIN" ]; then
  echo "[提示] 当前 Mac 未检测到 Python 3.10 及以上版本。"
  echo "请先访问 https://www.python.org/downloads/macos/ 下载安装 macOS 版 Python 3.12（双击 pkg 安装包按提示下一步即可），安装完成后再次双击本文件。"
  read -r -p "按回车键关闭窗口..."
  exit 1
fi

VENV_PY=".venv/bin/python"
if [ ! -x "$VENV_PY" ]; then
  echo "[1/2] 首次运行：正在初始化本机独立运行环境 (.venv)..."
  "$PY_BIN" -m venv .venv || {
    echo "[错误] 虚拟环境创建失败，请检查磁盘剩余空间或 Python 安装完整性。"
    read -r -p "按回车键关闭窗口..."
    exit 1
  }
fi

if ! "$VENV_PY" -c "import fastapi, uvicorn, pandas, openpyxl, pdfplumber, yaml, cryptography, multipart" >/dev/null 2>&1; then
  echo "[2/2] 首次运行：正在自动安装财务引擎依赖（约 20~40 秒，仅首次启动需要）..."
  "$VENV_PY" -m pip install --upgrade pip -q -i https://pypi.tuna.tsinghua.edu.cn/simple >/dev/null 2>&1 || true
  if ! "$VENV_PY" -m pip install -r finance-server/requirements.txt -i https://pypi.tuna.tsinghua.edu.cn/simple; then
    echo "[提示] 国内镜像波动，正在自动切换官方 PyPI 源重试..."
    "$VENV_PY" -m pip install -r finance-server/requirements.txt || {
      echo "[错误] 依赖自动安装未完成，请检查网络连接后重新双击启动。"
      read -r -p "按回车键关闭窗口..."
      exit 1
    }
  fi
  echo "[OK] 财务引擎环境准备完毕！"
fi

"$VENV_PY" 启动财务系统.py --app-window
if [ $? -ne 0 ]; then
  echo ""
  echo "[提示] 服务启动异常，详细日志请查看 finance-server/logs/uvicorn_stdout.log"
  read -r -p "按回车键关闭窗口..."
fi
