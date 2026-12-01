@echo off
setlocal
cd /d "%~dp0"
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
    echo Python 3.10 or newer not found. Check python --version or py --version.
    pause
    exit /b 1
)
%PY_CMD% -m pip install --upgrade pyinstaller
if errorlevel 1 goto error
%PY_CMD% -m PyInstaller --noconfirm --clean --onefile --windowed --name "WageCalculatior" wage_calculatior.py
if errorlevel 1 goto error
echo.
echo Build complete: dist\WageCalculatior.exe
pause
exit /b 0
:error
echo EXE build failed. See error details above.
pause
exit /b 1
