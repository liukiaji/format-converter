@echo off
chcp 65001 >nul
setlocal
set "ROOT=%~dp0"
set "PY=%ROOT%.venv\Scripts\python.exe"
if not exist "%PY%" set "PY=python"
"%PY%" "%ROOT%plugins\format-converter\skills\format-convert\scripts\fc.py" %*
exit /b %ERRORLEVEL%
