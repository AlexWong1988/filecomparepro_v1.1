@echo off
REM ============================================================
REM  FileCompare Pro - Build Script (Windows 11)
REM  Creates a portable single-folder executable
REM ============================================================

echo.
echo  ========================================
echo   FileCompare Pro - Build Script
echo  ========================================
echo.

REM Check Python
python --version >nul 2>&1
if errorlevel 1 (
    echo [ERROR] Python not found. Please install Python 3.10+ first.
    pause
    exit /b 1
)

REM Install dependencies
echo [1/3] Installing dependencies...
pip install -r requirements.txt --quiet
if errorlevel 1 (
    echo [ERROR] Failed to install dependencies.
    pause
    exit /b 1
)

REM Find customtkinter path for --collect-all
echo [2/3] Locating customtkinter package...
for /f "tokens=*" %%i in ('python -c "import customtkinter; import os; print(os.path.dirname(customtkinter.__file__))"') do set CTK_PATH=%%i

if "%CTK_PATH%"=="" (
    echo [WARNING] Could not locate customtkinter path. Build may fail.
)

REM Build with PyInstaller
echo [3/3] Building portable executable...
pyinstaller ^
    --noconfirm ^
    --clean ^
    --name "FileComparePro" ^
    --windowed ^
    --onedir ^
    --collect-all customtkinter ^
    --hidden-import=openpyxl ^
    --hidden-import=json ^
    --hidden-import=csv ^
    --hidden-import=difflib ^
    --hidden-import=configparser ^
    --hidden-import=xml.etree.ElementTree ^
    --hidden-import=xml.dom.minidom ^
    --hidden-import=hashlib ^
    file_compare_pro.py

if errorlevel 1 (
    echo.
    echo [ERROR] Build failed. Check the output above.
    pause
    exit /b 1
)

echo.
echo  ========================================
echo   BUILD SUCCESSFUL!
echo  ========================================
echo.
echo  Output folder: dist\FileComparePro\
echo  Run: dist\FileComparePro\FileComparePro.exe
echo.
echo  To distribute: zip the entire FileComparePro folder.
echo  No installation needed on target machines.
echo.
pause
