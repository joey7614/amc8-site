@echo off
cd /d "%~dp0"
set PYTHONUTF8=1
py -3 publish.py %*
echo.
pause
