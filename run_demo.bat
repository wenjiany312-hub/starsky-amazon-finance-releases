@echo off
chcp 65001 >nul
cd /d %~dp0
echo ============================================================
echo  示例公司全流程演示（虚构数据，约30秒）
echo ============================================================
if not exist "AI技能包母本\工具脚本\quarter_close.py" (echo 请先在本目录解压完整包 & pause & exit /b 1)
python -m pip install -r "AI技能包母本\工具脚本equirements.txt" -q
echo.
echo 正在生成全套报表...
cd "01-店铺财务汇总-示例演示"
python 工具脚本\generate_all.py
if errorlevel 1 (echo 流程报错，请把上方红色日志发给支持渠道 & pause & exit /b 1)
echo.
echo 完成！即将打开报表总入口 index.html
start "" "生成报表\index.html"
pause
