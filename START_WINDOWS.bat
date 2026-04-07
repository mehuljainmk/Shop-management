@echo off
title ShopMaster Pro
color 0A
echo.
echo  ╔══════════════════════════════════════════╗
echo  ║   ShopMaster Pro  —  VAT @ 13%%           ║
echo  ║   Pure Python  —  No database needed     ║
echo  ╚══════════════════════════════════════════╝
echo.

:: Check Python
python --version >nul 2>&1
IF %ERRORLEVEL% NEQ 0 (
    color 0C
    echo  ERROR: Python not installed!
    echo  Download from: https://python.org
    echo  IMPORTANT: Tick "Add Python to PATH" during install!
    echo.
    pause
    exit /b 1
)

:: Install openpyxl if not installed (only external package needed)
IF NOT EXIST ".deps_ok" (
    echo  Installing openpyxl (only needed once)...
    pip install openpyxl
    echo done > .deps_ok
    echo.
)

echo  Data will be saved in the "data" folder.
echo  Excel files will be in "data\excel" folder.
echo.
echo  Open your browser at:  http://localhost:8000
echo  Press Ctrl+C to stop.
echo  ══════════════════════════════════════════
echo.
python app.py
pause
