@echo off
title Service Report Excel Formatter
cd /d "%~dp0"

python -c "import openpyxl" >nul 2>&1
if errorlevel 1 (
    echo Installing openpyxl...
    python -m pip install openpyxl
    if errorlevel 1 (
        echo Failed to install openpyxl. Please make sure Python is installed and on PATH.
        pause
        exit /b 1
    )
)

start "" pythonw app.py
if errorlevel 1 (
    python app.py
    pause
)
