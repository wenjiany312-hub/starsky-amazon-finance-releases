@echo off
chcp 65001 >nul
cd /d "%~dp0"
if exist "C:\Users\Administrator\Python312\pythonw.exe" (
    start "" "C:\Users\Administrator\Python312\pythonw.exe" "%~dp0启动财务系统.pyw"
) else (
    python "%~dp0启动财务系统.py"
)
