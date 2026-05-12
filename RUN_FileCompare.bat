@echo off
REM ════════════════════════════════════════════
REM  FileCompare Pro - Launcher
REM  Just double-click this file to run.
REM  Dependencies install automatically.
REM ════════════════════════════════════════════

cd /d "%~dp0"

REM Try python, then py (Windows launcher)
where python >nul 2>&1
if %errorlevel%==0 (
    python file_compare_pro.py
    goto :end
)

where py >nul 2>&1
if %errorlevel%==0 (
    py file_compare_pro.py
    goto :end
)

echo.
echo  [ERROR] Python not found.
echo  Please install Python 3.10+ from https://www.python.org
echo  Make sure to check "Add Python to PATH" during install.
echo.
pause

:end
