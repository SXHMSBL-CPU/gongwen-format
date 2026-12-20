@echo off
rem ============================================================
rem  Build the standalone exe (no Python needed on target PC)
rem  Requires Python + internet for the first run only.
rem ============================================================
cd /d "%~dp0"

where python.exe >nul 2>nul
if not %errorlevel%==0 (
    echo Python was not found. Install Python 3.9+ first.
    pause
    exit /b 1
)

python.exe "%~dp0build_exe.py"
echo.
pause
