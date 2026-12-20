# -*- coding: utf-8 -*-
"""在 Windows 桌面安装或卸载「星空亚马逊财务系统.lnk」快捷方式（沿用星空四角星图标与无黑框启动）。"""

from __future__ import annotations

import argparse
import base64
import os
import shutil
import subprocess
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent
LINK_NAME = "星空亚马逊财务系统.lnk"
LEGACY_LINK_NAME = "亚马逊财务系统.lnk"
ICON_TARGET = ROOT / "assets" / "finance-system.ico"
ICON_FALLBACK = ROOT / "发布包源码" / "assets" / "icon.ico"

PS_SCRIPT = r"""
$ws = New-Object -ComObject WScript.Shell
$linkDir = if ($env:LINK_DIR) { $env:LINK_DIR } else { [Environment]::GetFolderPath('Desktop') }
$lnk = Join-Path $linkDir $env:LINK_NAME
$legacy = Join-Path $linkDir $env:LEGACY_LINK_NAME
if ($env:LINK_ACTION -eq 'remove') {
    if (Test-Path $lnk) { Remove-Item $lnk -Force; Write-Output ('REMOVED:' + $lnk) }
    if (Test-Path $legacy) { Remove-Item $legacy -Force; Write-Output ('REMOVED:' + $legacy) }
} else {
    $o = $ws.CreateShortcut($lnk)
    $o.TargetPath = $env:TARGET_EXE
    $o.Arguments = $env:TARGET_ARGS
    $o.WorkingDirectory = $env:TOOLKIT_DIR
    $o.IconLocation = $env:TOOLKIT_ICON
    $o.Description = '星空亚马逊财务系统 · 一人公司业财一体工作台（点击启动本地工作台）'
    $o.Save()
    if (Test-Path $legacy) {
        $ol = $ws.CreateShortcut($legacy)
        $ol.TargetPath = $env:TARGET_EXE
        $ol.Arguments = $env:TARGET_ARGS
        $ol.WorkingDirectory = $env:TOOLKIT_DIR
        $ol.IconLocation = $env:TOOLKIT_ICON
        $ol.Description = '星空亚马逊财务系统 · 一人公司业财一体工作台'
        $ol.Save()
    }
    Write-Output ('CREATED:' + $lnk)
}
"""


def ensure_icon() -> Path:
    """确保根目录 assets/finance-system.ico 与 icon.ico 同步存在。"""
    if ICON_FALLBACK.exists():
        ICON_TARGET.parent.mkdir(parents=True, exist_ok=True)
        shutil.copy2(ICON_FALLBACK, ICON_TARGET)
        return ICON_TARGET
    if ICON_TARGET.exists():
        return ICON_TARGET
    raise SystemExit("[ERROR] 未找到应用图标源文件，请先运行 图标生成器.py")


def main() -> None:
    if sys.stdout and getattr(sys.stdout, "encoding", None) and sys.stdout.encoding.lower() != "utf-8":
        sys.stdout.reconfigure(encoding="utf-8")

    parser = argparse.ArgumentParser(description="安装/卸载星空亚马逊财务系统桌面快捷方式")
    parser.add_argument("--remove", action="store_true", help="卸载桌面快捷方式")
    parser.add_argument("--link-dir", help="指定快捷方式目录（默认当前用户桌面）")
    args = parser.parse_args()

    icon_path = ensure_icon() if not args.remove else ICON_TARGET
    launcher_pyw = ROOT / "启动财务系统.pyw"
    if not args.remove and not launcher_pyw.exists():
        raise SystemExit(f"[ERROR] 缺少启动脚本：{launcher_pyw}")

    exe_path = Path(sys.executable)
    pythonw_exe = exe_path.with_name("pythonw.exe")
    target_exe = str(pythonw_exe if pythonw_exe.exists() else exe_path)

    env = os.environ.copy()
    env["LINK_NAME"] = LINK_NAME
    env["LEGACY_LINK_NAME"] = LEGACY_LINK_NAME
    env["TOOLKIT_DIR"] = str(ROOT)
    env["TARGET_EXE"] = target_exe
    env["TARGET_ARGS"] = f'"{launcher_pyw}"'
    env["TOOLKIT_ICON"] = str(icon_path)
    env["LINK_ACTION"] = "remove" if args.remove else "install"
    env["LINK_DIR"] = args.link_dir or ""

    encoded = base64.b64encode(PS_SCRIPT.encode("utf-16-le")).decode("ascii")
    result = subprocess.run(
        ["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-EncodedCommand", encoded],
        capture_output=True, text=True, encoding="utf-8", errors="replace", env=env,
    )
    if result.returncode != 0:
        raise SystemExit(f"[ERROR] 创建桌面图标失败：{result.stderr or result.stdout}")
    print((result.stdout or "").strip())


if __name__ == "__main__":
    main()
