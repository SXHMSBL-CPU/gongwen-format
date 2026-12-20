@echo off
rem ============================================================
rem  Word document format tool - launcher (double click me)
rem  Uses pythonw.exe so no black console window shows up.
rem ============================================================
cd /d "%~dp0"

where pythonw.exe >nul 2>nul
if %errorlevel%==0 (
    start "" pythonw.exe "%~dp0gui.py"
    exit /b
)

where pyw.exe >nul 2>nul
if %errorlevel%==0 (
    start "" pyw.exe "%~dp0gui.py"
    exit /b
)

where py.exe >nul 2>nul
if %errorlevel%==0 (
    start "" py.exe -w "%~dp0gui.py"
    exit /b
)

where python.exe >nul 2>nul
if %errorlevel%==0 (
    python.exe "%~dp0gui.py"
    exit /b
)

echo.
echo  Python was not found on this computer.
echo  Python 3.9 or newer is required.
echo.
echo  Please install it from https://www.python.org/downloads/
echo  and remember to tick "Add python.exe to PATH" during setup,
echo  then run:  pip install python-docx
echo.
pause
