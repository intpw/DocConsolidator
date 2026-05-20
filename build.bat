@echo off
title DocConsolidator - Build

echo ============================================
echo  DocConsolidator - Build Standalone EXE
echo ============================================
echo.

:: Check Python
python --version >nul 2>&1
if errorlevel 1 (
    echo ERROR: Python not found. Install Python 3.8+ from python.org
    pause
    exit /b 1
)

echo [1/3] Installing dependencies...
pip install pymupdf python-docx pyinstaller --quiet
if errorlevel 1 (
    echo ERROR: pip install failed.
    pause
    exit /b 1
)

echo [2/3] Building standalone executable...
pyinstaller ^
    --onefile ^
    --windowed ^
    --name DocConsolidator ^
    --clean ^
    src\docconsolidator\app.py

if errorlevel 1 (
    echo.
    echo ERROR: Build failed. See output above.
    pause
    exit /b 1
)

echo.
echo [3/3] Done!
echo.
echo  Executable: dist\DocConsolidator.exe
echo.
echo  Copy DocConsolidator.exe anywhere — it needs no installation.
echo.
pause
