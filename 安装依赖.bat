@echo off
chcp 65001 >nul
cd /d "%~dp0"
echo [1/2] 正在安装星空财务系统运行依赖（首次约 30 秒）...
python -m pip install -r "finance-server\requirements.txt" -i https://pypi.tuna.tsinghua.edu.cn/simple
if errorlevel 1 (
    python -m pip install -r "finance-server\requirements.txt"
)
if errorlevel 1 (
    echo [错误] 依赖安装失败：请确认已安装 Python 3.10+ 并勾选 Add to PATH
    pause
    exit /b 1
)
echo [2/2] 依赖安装就绪，可双击「启动财务系统.bat」开始使用！
pause
