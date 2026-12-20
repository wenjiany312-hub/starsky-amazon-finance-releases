@echo off
chcp 65001 >nul
cd /d "%~dp0"
"C:\Users\Administrator\Python312\python.exe" "%~dp0安装桌面图标.py" --remove
pause
