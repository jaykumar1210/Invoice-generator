@echo off
cd /d "%~dp0" || exit /b 1
REM CUTA Invoice Generator 2026 - Easy Launcher for Windows
REM Double-click this file to start the application

echo ================================================
echo CUTA Invoice Generator 2026
echo 3%% Increase on Membership Dues Only
echo Province-Based Tax Calculation
echo ================================================
echo.
echo Starting CUTA invoice generator...
echo.

REM Check if Python is installed
python --version >nul 2>&1
if errorlevel 1 (
    echo ERROR: Python is not installed or not in PATH
    echo Please install Python 3.8 or higher from python.org
    echo.
    pause
    exit /b 1
)

echo Python found!
echo.

REM Check if required packages are installed
python -c "import openpyxl, reportlab" >nul 2>&1
if errorlevel 1 (
    echo Installing required packages...
    python -m pip install openpyxl reportlab
    if errorlevel 1 exit /b 1
    echo.
)

echo Launching CUTA Invoice Generator...
echo.

REM Run the CUTA GUI application
python cuta_invoice_generator_gui.py

if errorlevel 1 (
    echo.
    echo ERROR: Application failed to start
    echo Check the error messages above
    echo.
    pause
)
