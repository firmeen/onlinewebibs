@echo off
title OIC AUTO AUTH WATCHDOG
cd /d "%~dp0"

set "PYTHON=python"

if exist ".venv\Scripts\python.exe" (
    set "PYTHON=.venv\Scripts\python.exe"
)

"%PYTHON%" -c "import time; from oic_collector import launch_auto_auth; exec('while True:\n launch_auto_auth()\n time.sleep(5)')"

pause