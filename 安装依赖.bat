@echo off
chcp 65001 >nul
cd /d %~dp0
echo [1/2] 安装依赖（首次约1分钟）...
python -m pip install -r "AI技能包母本\工具脚本equirements.txt" -q
if errorlevel 1 (echo 依赖安装失败：请确认已安装 Python 并勾选 Add to PATH & pause & exit /b 1)
echo [2/2] 依赖就绪。
pause
