@echo off
chcp 65001 >nul
title Format Converter
set "ROOT=%~dp0"
set "PY=%ROOT%.venv\Scripts\python.exe"
if not exist "%PY%" set "PY=python"
"%PY%" "%ROOT%plugins\format-converter\app\server.py" --open
echo.
echo Server stopped. Press any key to close...
pause >nul
