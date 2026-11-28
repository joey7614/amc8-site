@echo off
rem AMC 8 教学网站 —— 局域网启动器
cd /d "%~dp0"
title AMC8 教学网站 (端口 8787)
echo 正在启动 AMC 8 教学网站...
echo （启动后保持本窗口打开；关掉窗口 = 停止网站）
echo.
py -3 serve.py 8787
if errorlevel 1 (
    echo.
    echo [py 启动器未找到 Python，改用 python 重试...]
    python serve.py 8787
)
echo.
echo 若上方提示 "端口已被占用"，说明网站已经在运行，直接访问即可。
pause
