@echo off
setlocal
cd /d "%~dp0"

where python >nul 2>nul
if not errorlevel 1 (
  python start.py %*
) else (
  py -3 start.py %*
)

if errorlevel 1 (
  echo.
  echo bookSlice 启动失败。请确认已安装 Python 3.10 或更高版本。
  pause
)
