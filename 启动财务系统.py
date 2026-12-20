# -*- coding: utf-8 -*-
"""亚马逊一人公司财务系统 v2.0 · 一键启动器（支持原生独立桌面应用窗口模式与浏览器模式）。

功能：
1. 优先检测已运行的本地财务服务（默认端口 18765，支持 FINANCE_PORT 与自动顺延 18766..18770）；
2. 未就绪则在后台拉起 FastAPI 财务服务（无黑框，标准输出日志写入 finance-server/logs/uvicorn_stdout.log）；
3. 健康检查通过并校验服务身份后，支持以 Edge/Chrome `--app` 原生无地址栏独立桌面窗口或系统默认浏览器打开；
4. 支持参数：
   --app-window   以独立桌面软件窗口打开（无浏览器标签栏/地址栏，适合桌面图标启动）
   --no-browser   仅后台启动服务，不弹出窗口
   --status       查看本地服务运行状态
   --stop         停止本财务系统后台进程
"""

from __future__ import annotations

import argparse
import json
import os
from pathlib import Path
import shutil
import socket
import subprocess
import sys
import time
import urllib.error
import urllib.request
import webbrowser

ROOT = Path(__file__).resolve().parent
SERVER_DIR = ROOT / "finance-server"
LOG_DIR = SERVER_DIR / "logs"
PID_FILE = LOG_DIR / "server.pid"
PORT_FILE = LOG_DIR / "server.port"
DEFAULT_PORT = int(os.getenv("FINANCE_PORT", "18765"))
CANDIDATE_PORTS = [DEFAULT_PORT, *[p for p in range(18766, 18771) if p != DEFAULT_PORT]]
SERVICE_IDENTITY = "amazon-one-person-finance"


def _build_base_url(port: int) -> str:
    return f"http://127.0.0.1:{port}"


def is_server_alive(port: int) -> bool:
    """探测指定端口是否为当前财务系统健康服务（校验响应体服务标识）。"""
    health_url = f"{_build_base_url(port)}/api/v1/health"
    try:
        with urllib.request.urlopen(health_url, timeout=1.5) as resp:
            if resp.status != 200:
                return False
            payload = json.loads(resp.read().decode("utf-8"))
            return payload.get("status") == "ok" and payload.get("service") == SERVICE_IDENTITY
    except (urllib.error.URLError, TimeoutError, OSError, json.JSONDecodeError, ValueError):
        return False


def is_port_free(port: int) -> bool:
    """检测本机回环指定端口是否空闲可绑定。"""
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as probe:
        probe.settimeout(0.2)
        if probe.connect_ex(("127.0.0.1", port)) == 0:
            return False
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as sock:
        try:
            sock.bind(("127.0.0.1", port))
            return True
        except OSError:
            return False


def _read_recorded_port() -> int | None:
    if not PORT_FILE.exists():
        return None
    try:
        return int(PORT_FILE.read_text(encoding="utf-8").strip())
    except (ValueError, OSError):
        return None


def resolve_active_or_free_port() -> tuple[int, bool]:
    """优先复用已存活财务服务端口，否则从候选端口中挑选第一个空闲端口。"""
    recorded = _read_recorded_port()
    if recorded is not None and is_server_alive(recorded):
        return recorded, True

    for port in CANDIDATE_PORTS:
        if is_server_alive(port):
            PORT_FILE.parent.mkdir(parents=True, exist_ok=True)
            PORT_FILE.write_text(str(port), encoding="utf-8")
            return port, True

    for port in CANDIDATE_PORTS:
        if is_port_free(port):
            return port, False

    raise SystemExit(f"[ERROR] 候选端口 {CANDIDATE_PORTS} 均被占用，请设置环境变量 FINANCE_PORT 指定空闲端口。")


def _preferred_python() -> str:
    exe = Path(sys.executable)
    if exe.name.lower() == "pythonw.exe":
        py = exe.with_name("python.exe")
        if py.exists():
            return str(py)
    return str(exe)


def ensure_runtime_dependencies() -> None:
    """首次在新电脑启动时自动补齐缺失的核心 Python 依赖包（优先清华镜像，失败回退官方源）。"""
    py = _preferred_python()
    probe = subprocess.run(
        [py, "-c", "import fastapi, uvicorn, pandas, openpyxl, pdfplumber, yaml, cryptography, multipart"],
        capture_output=True,
    )
    if probe.returncode == 0:
        return
    req_file = SERVER_DIR / "requirements.txt"
    if not req_file.is_file():
        return
    print("[INIT] 检测到首次运行缺少部分运行库，正在为您自动安装依赖（约 30 秒）...")
    r = subprocess.run(
        [py, "-m", "pip", "install", "-r", str(req_file), "-i", "https://pypi.tuna.tsinghua.edu.cn/simple"],
    )
    if r.returncode != 0:
        subprocess.run([py, "-m", "pip", "install", "-r", str(req_file)], check=True)


def start_server_background(port: int) -> None:
    """在后台启动 uvicorn 服务进程，不弹出额外控制台窗口。"""
    LOG_DIR.mkdir(parents=True, exist_ok=True)
    creationflags = getattr(subprocess, "CREATE_NO_WINDOW", 0)
    env = os.environ.copy()
    env.setdefault("FINANCE_WORKSPACE_ROOT", str(ROOT))
    with (LOG_DIR / "uvicorn_stdout.log").open("wb") as stdout_log:
        proc = subprocess.Popen(
            [_preferred_python(), "-m", "uvicorn", "app.main:app", "--host", "127.0.0.1", "--port", str(port)],
            cwd=str(SERVER_DIR),
            env=env,
            stdout=stdout_log,
            stderr=subprocess.STDOUT,
            creationflags=creationflags,
        )
        PID_FILE.write_text(str(proc.pid), encoding="utf-8")
        PORT_FILE.write_text(str(port), encoding="utf-8")


def wait_until_ready(port: int, timeout_sec: float = 15.0) -> bool:
    """等待后端健康接口就绪。"""
    deadline = time.time() + timeout_sec
    while time.time() < deadline:
        if is_server_alive(port):
            return True
        time.sleep(0.4)
    return False


def _find_chromium_app_host() -> str | None:
    """查找 Windows / macOS 系统内置 Edge 或 Chrome 用于开启原生无地址栏桌面窗口。"""
    candidates = [
        r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
        r"C:\Program Files\Microsoft\Edge\Application\msedge.exe",
        r"C:\Program Files\Google\Chrome\Application\chrome.exe",
        r"C:\Program Files (x86)\Google\Chrome\Application\chrome.exe",
        "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome",
        "/Applications/Microsoft Edge.app/Contents/MacOS/Microsoft Edge",
    ]
    for path in candidates:
        if Path(path).is_file():
            return path
    for cmd in ("msedge", "chrome"):
        found = shutil.which(cmd)
        if found:
            return found
    return None


def open_desktop_app_window(url: str) -> None:
    """优先使用系统 Edge/Chrome --app 模式打开原生桌面软件窗口，不可用则回退默认浏览器。"""
    host = _find_chromium_app_host()
    if host:
        try:
            subprocess.Popen([host, f"--app={url}", "--window-size=1440,920"])
            return
        except OSError:
            pass
    webbrowser.open(url)


def stop_server() -> None:
    """根据 PID 文件停止后台服务进程并清理运行时记录文件。"""
    if not PID_FILE.exists():
        PORT_FILE.unlink(missing_ok=True)
        print("[INFO] 未发现运行中的 PID 记录。")
        return
    try:
        pid = int(PID_FILE.read_text(encoding="utf-8").strip())
        if sys.platform == "win32":
            creationflags = getattr(subprocess, "CREATE_NO_WINDOW", 0)
            subprocess.run(
                ["taskkill", "/PID", str(pid), "/F"],
                capture_output=True,
                check=False,
                creationflags=creationflags,
            )
        else:
            os.kill(pid, 15)
        print(f"[OK] 已停止财务系统后台服务 (PID={pid})")
    except Exception as exc:
        print(f"[WARN] 停止服务时遇到提示：{exc}")
    finally:
        PID_FILE.unlink(missing_ok=True)
        PORT_FILE.unlink(missing_ok=True)


def main(argv: list[str] | None = None) -> None:
    if sys.stdout and getattr(sys.stdout, "encoding", None) and sys.stdout.encoding.lower() != "utf-8":
        sys.stdout.reconfigure(encoding="utf-8")

    parser = argparse.ArgumentParser(description="星空亚马逊财务系统启动器 v2.0")
    parser.add_argument("--app-window", action="store_true", help="以无地址栏原生桌面应用窗口打开")
    parser.add_argument("--no-browser", action="store_true", help="仅后台启动服务，不自动打开窗口")
    parser.add_argument("--status", action="store_true", help="查询后台服务运行状态")
    parser.add_argument("--stop", action="store_true", help="停止后台服务")
    args = parser.parse_args(argv)

    if args.status:
        port = _read_recorded_port() or DEFAULT_PORT
        alive = is_server_alive(port)
        display_port = port if alive else DEFAULT_PORT
        print(f"[STATUS] {'运行中' if alive else '未启动'} -> {_build_base_url(display_port)}")
        return

    if args.stop:
        stop_server()
        return

    port, already_running = resolve_active_or_free_port()
    if not already_running:
        ensure_runtime_dependencies()
        start_server_background(port)
        if not wait_until_ready(port):
            raise SystemExit(f"[ERROR] 本地财务服务启动超时，请查看 {LOG_DIR / 'uvicorn_stdout.log'}")

    base_url = _build_base_url(port)
    print(f"[OK] 星空亚马逊财务系统已就绪：{base_url}")
    if not args.no_browser:
        if args.app_window:
            open_desktop_app_window(base_url)
        else:
            webbrowser.open(base_url)


if __name__ == "__main__":
    main()
