@echo off
title ExcelFlow - PDF & Image to Microsoft Excel Setup
echo ========================================================================
echo   ExcelFlow - Document Intelligence & Microsoft Excel Automation Setup
echo ========================================================================
echo.

where python >nul 2>nul
if %errorlevel% neq 0 (
    echo [ERROR] Python is not installed or not in PATH.
    exit /b 1
)

where node >nul 2>nul
if %errorlevel% neq 0 (
    echo [ERROR] Node.js is not installed or not in PATH.
    exit /b 1
)

echo [1/4] Setting up Python Virtual Environment...
cd /d "%~dp0backend"
if not exist "venv" (
    python -m venv venv
)
call venv\Scripts\activate.bat

echo [2/4] Upgrading pip and installing backend dependencies...
python -m pip install --upgrade pip
pip install -r requirements.txt

echo [3/4] Checking backend configuration...
if not exist ".env" (
    copy .env.example .env
    echo Created backend\.env from .env.example
)

echo [4/4] Installing frontend dependencies...
cd /d "%~dp0frontend"
call npm install

echo.
echo ========================================================================
echo   Setup Complete. Run start.bat to launch ExcelFlow.
echo ========================================================================
pause
