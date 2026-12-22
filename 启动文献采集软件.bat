@echo off
chcp 65001 >nul
title 文献采集软件
cd /d "%~dp0"
where py >nul 2>nul
if %errorlevel%==0 (
  start "" pyw -3 "文献采集软件.py" 2>nul || py -3 "文献采集软件.py"
  goto :eof
)
where pythonw >nul 2>nul
if %errorlevel%==0 (
  start "" pythonw "文献采集软件.py"
) else (
  python "文献采集软件.py"
)
pause