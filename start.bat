@echo off
title Intelligent Multimodal RAG Automation
echo ========================================================
echo   INTELLIGENT MULTIMODAL RAG AUTOMATION PLATFORM
echo ========================================================
echo.

REM 1. Verify Python
python --version >nul 2>&1
if errorlevel 1 (
    echo [ERROR] Python is not found in system PATH.
    echo Please install Python 3.10+ and re-run.
    pause
    exit /b 1
)

REM 2. Verify Node
node --version >nul 2>&1
if errorlevel 1 (
    echo [ERROR] Node.js is not found in system PATH.
    echo Please install Node.js 18+ and re-run.
    pause
    exit /b 1
)

echo [1/3] Starting FastAPI Backend on http://localhost:8000 ...
start "RAG Backend Server" cmd /k "cd backend && python -m uvicorn app.main:app --host 0.0.0.0 --port 8000 --reload"

echo [2/3] Starting Vite React Frontend on http://localhost:5173 ...
start "RAG Frontend Server" cmd /k "cd frontend && npm run dev"

echo.
echo ========================================================
echo   Application Launched Successfully!
echo   ------------------------------------------------------
echo   Frontend UI:      http://localhost:5173
echo   Backend API:      http://localhost:8000
echo   API Swagger Docs: http://localhost:8000/docs
echo ========================================================
echo.
pause
