@echo off
title Build Excel Formatter Studio (.exe)
cd /d "%~dp0"

echo Checking PyInstaller...
python -c "import PyInstaller" >nul 2>&1
if errorlevel 1 (
    echo Installing PyInstaller...
    python -m pip install pyinstaller
    if errorlevel 1 (
        echo Failed to install PyInstaller.
        pause
        exit /b 1
    )
)

echo Building standalone EXE...
python -m PyInstaller --noconfirm --onefile --windowed --name "ExcelFormatterStudio" app.py
if errorlevel 1 (
    echo Build failed.
    pause
    exit /b 1
)

echo.
echo DONE! Your desktop app is ready at:
echo %~dp0dist\ExcelFormatterStudio.exe
pause
