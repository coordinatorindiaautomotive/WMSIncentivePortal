@echo off
setlocal enabledelayedexpansion
title India Automotives - Warehouse Incentive Portal (FastAPI)

cd /d "%~dp0"

echo ============================================================
echo   India Automotives - Warehouse Incentive Tracker (Pro UI)
echo ============================================================
echo.

if not exist ".venv\Scripts\python.exe" (
    echo [INFO] Virtual environment not found. Running setup...
    where py >nul 2>&1
    if !errorlevel!==0 (
        py -3 -m venv .venv
    ) else (
        python -m venv .venv
    )
)

call ".venv\Scripts\activate.bat"

python -c "import fastapi, uvicorn, python_multipart, supabase, pandas, openpyxl, xlrd, dotenv" >nul 2>&1
if %errorlevel% neq 0 (
    echo [INFO] Installing FastAPI server dependencies...
    python -m pip install -r requirements.txt
    if !errorlevel! neq 0 (
        echo [ERROR] Installation failed. Check internet connection.
        pause
        exit /b 1
    )
    echo.
)

echo [INFO] Starting portal at http://127.0.0.1:8000 ...
echo [INFO] Press Ctrl+C in this window to stop the server.
echo.

start "" "http://127.0.0.1:8000"
python -m uvicorn server:app --host 127.0.0.1 --port 8000

if %errorlevel% neq 0 (
    echo.
    echo [ERROR] Server exited with code %errorlevel%.
    pause
)

endlocal
