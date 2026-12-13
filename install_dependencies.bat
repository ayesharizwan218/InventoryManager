@echo off
title Business Record Manager - Install Dependencies
echo ========================================================
echo   Business Record Manager - Dependency Installer
echo ========================================================
echo.
python --version >nul 2>&1
if errorlevel 1 (
    echo [ERROR] Python is not installed or not added to PATH.
    echo Please install Python 3.9+ from https://www.python.org/downloads/
    echo Make sure to check "Add Python to PATH" during installation.
    pause
    exit /b 1
)

echo Upgrading pip and installing required packages (openpyxl)...
python -m pip install --upgrade pip
python -m pip install -r requirements.txt

if errorlevel 1 (
    echo.
    echo [WARNING] Could not install optional packages. CSV export and core SQLite features will still work offline.
) else (
    echo.
    echo [SUCCESS] All dependencies installed successfully!
)
echo.
pause
