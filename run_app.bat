@echo off
title Business Record Manager
cd /d "%~dp0"
python --version >nul 2>&1
if errorlevel 1 (
    echo [ERROR] Python is not installed or not in PATH.
    pause
    exit /b 1
)
start "" pythonw app.py
if errorlevel 1 (
    python app.py
)
