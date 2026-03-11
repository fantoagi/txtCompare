@echo off
REM Build Windows exe (ASCII-only to avoid encoding issues)
chcp 65001 >nul
cd /d "%~dp0"

echo Installing Python dependencies...
python -m pip install pyinstaller openpyxl
if %errorlevel% neq 0 (
    echo Failed to install dependencies. Check Python and pip in PATH.
    pause
    exit /b 1
)

echo.
echo Building Windows executable...
python -m PyInstaller --noconfirm --onefile --windowed --name txt_compare --hidden-import openpyxl txt_compare.py
if %errorlevel% neq 0 (
    echo Build failed.
    pause
    exit /b 1
)

echo.
echo Done. Executable: dist\txt_compare.exe
pause
