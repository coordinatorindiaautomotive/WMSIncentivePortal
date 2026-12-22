@echo off
setlocal enabledelayedexpansion
title India Automotives - Warehouse Incentive Tracker

:: Always run from the folder containing this .bat file
cd /d "%~dp0"

echo ============================================================
echo   India Automotives - Warehouse Incentive Tracker
echo ============================================================
echo.

:: Detect Python executable (prefer py launcher, fallback to python)
set "PYTHON_CMD="
where py >nul 2>&1
if %errorlevel%==0 (
    py -3 --version >nul 2>&1
    if !errorlevel!==0 (
        set "PYTHON_CMD=py -3"
    )
)
if not defined PYTHON_CMD (
    where python >nul 2>&1
    if !errorlevel!==0 (
        python --version >nul 2>&1
        if !errorlevel!==0 (
            set "PYTHON_CMD=python"
        )
    )
)

if not defined PYTHON_CMD (
    echo [ERROR] Python 3.11+ was not found on your system.
    echo Please install Python from https://www.python.org/downloads/
    echo Make sure to check "Add Python to PATH" during installation.
    echo.
    pause
    exit /b 1
)

echo [OK] Using Python:
%PYTHON_CMD% --version
echo.

:: Create virtual environment on first run
if not exist ".venv\Scripts\python.exe" (
    echo [INFO] Creating virtual environment .venv ...
    %PYTHON_CMD% -m venv .venv
    if !errorlevel! neq 0 (
        echo [ERROR] Failed to create virtual environment.
        pause
        exit /b 1
    )
)

:: Activate virtual environment
call ".venv\Scripts\activate.bat"

:: Install dependencies if Streamlit is not yet installed in .venv
python -c "import streamlit, supabase, plotly, openpyxl, xlrd, dotenv" >nul 2>&1
if %errorlevel% neq 0 (
    echo [INFO] Installing required packages from requirements.txt...
    python -m pip install --upgrade pip
    python -m pip install -r requirements.txt
    if !errorlevel! neq 0 (
        echo [ERROR] Package installation failed. Check your internet connection and try again.
        pause
        exit /b 1
    )
    echo [OK] All packages installed successfully.
    echo.
)

:: Helpful reminder if .env does not exist yet
if not exist ".env" (
    echo [WARNING] .env file not found!
    echo Copy .env.example to .env and add your SUPABASE_URL and SUPABASE_KEY.
    echo The app will still open and show setup instructions.
    echo.
)

echo [INFO] Starting Streamlit server...
echo [INFO] Press Ctrl+C in this window to stop the application.
echo.

python -m streamlit run app.py

if %errorlevel% neq 0 (
    echo.
    echo [ERROR] Application exited with error code %errorlevel%.
    pause
)

endlocal
