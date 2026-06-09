@echo off
title Zamzam Mall Label Generator v6
python --version >nul 2>&1
if errorlevel 1 (
    echo Python is not installed! https://www.python.org/downloads/
    pause & exit
)
python -c "import sys; sys.exit(0 if sys.version_info >= (3,6) else 1)" >nul 2>&1
if errorlevel 1 (
    echo Python 3.6+ required! https://www.python.org/downloads/
    pause & exit
)
python -c "import barcode"      >nul 2>&1 || pip install python-barcode --quiet --no-cache-dir
python -c "from PIL import Image">nul 2>&1 || pip install Pillow         --quiet --no-cache-dir
python -c "import win32com"     >nul 2>&1 || pip install pywin32         --quiet --no-cache-dir
python -c "import pdfplumber"   >nul 2>&1 || pip install pdfplumber      --quiet --no-cache-dir
python -c "import openpyxl"     >nul 2>&1 || pip install openpyxl        --quiet --no-cache-dir
python -c "import tkinterdnd2"  >nul 2>&1 || pip install tkinterdnd2     --quiet --no-cache-dir
python "%~dp0main.py"
if errorlevel 1 (
    echo.
    echo ===== ERROR — check logs\app.log =====
    pause
)
