@echo off
setlocal
cd /d "%~dp0"
title Wage Calculatior - Startup

rem Prefer the Windows Python Launcher, but support installations without py.exe.
set "PY_CMD="
py -3.11 -c "import sys; assert sys.version_info >= (3,10)" >nul 2>&1
if not errorlevel 1 set "PY_CMD=py -3.11"
if not defined PY_CMD (
    py -3 -c "import sys; assert sys.version_info >= (3,10)" >nul 2>&1
    if not errorlevel 1 set "PY_CMD=py -3"
)
if not defined PY_CMD (
    python -c "import sys; assert sys.version_info >= (3,10)" >nul 2>&1
    if not errorlevel 1 set "PY_CMD=python"
)
if not defined PY_CMD (
    python3 -c "import sys; assert sys.version_info >= (3,10)" >nul 2>&1
    if not errorlevel 1 set "PY_CMD=python3"
)
if not defined PY_CMD (
    echo Unable to find Python 3.10 or newer using py, python, or python3.
    echo Try running: python --version
    echo Or: py --version
    pause
    exit /b 1
)

echo Starting Wage Calculatior using %PY_CMD% ...
%PY_CMD% "%~dp0wage_calculatior.py"
set "EXIT_CODE=%ERRORLEVEL%"
if not "%EXIT_CODE%"=="0" (
    echo.
    echo The app could not start. The actual Python error is shown above.
    echo Please copy or screenshot the error and share it for troubleshooting.
    pause
    exit /b %EXIT_CODE%
)
endlocal
