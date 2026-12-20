@echo off
setlocal
cd /d "%~dp0"
title Auto Print - Morning PDF Check
if not exist "venv\Scripts\python.exe" (
    echo Extract both check files next to run_auto.bat on the factory PC.
    pause
    exit /b 1
)
echo Open Illustrator, finish any jobs and close documents before testing.
echo Do not start orders until the check finishes.
"venv\Scripts\python.exe" -X utf8 -u morning_check.py
echo.
pause
