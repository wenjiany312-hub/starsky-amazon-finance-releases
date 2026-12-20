@echo off
chcp 65001 >nul
cd /d %~dp0
where python >nul 2>nul
if errorlevel 1 (
    echo [错误] 未找到 python。请先双击运行 安装依赖.bat 安装 Python 环境。
    pause
    exit /b 1
)
python 财务工具箱.py %*
pause
