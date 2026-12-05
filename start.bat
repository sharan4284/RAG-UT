@echo off
title ExcelFlow - PDF & Image to Microsoft Excel Automation
echo ========================================================================
echo   Starting ExcelFlow (PDF & Image to Microsoft Excel Automation)
echo ========================================================================
echo.

cd /d "%~dp0"

echo [1/2] Starting FastAPI Backend Server on http://127.0.0.1:8000 ...
start "ExcelFlow Backend" cmd /k "cd /d "%~dp0backend" && if exist "venv\Scripts\activate.bat" (call venv\Scripts\activate.bat) && python -m uvicorn app.main:app --host 127.0.0.1 --port 8000"

timeout /t 4 /nobreak >nul

echo [2/2] Starting Frontend App on http://localhost:5173 ...
start "ExcelFlow Frontend" cmd /k "cd /d "%~dp0frontend" && npm run dev -- --host 127.0.0.1 --port 5173"

timeout /t 3 /nobreak >nul
start "" http://localhost:5173

echo.
echo Services launched cleanly:
echo   Web App  : http://localhost:5173
echo   API Docs : http://127.0.0.1:8000/docs
echo.
