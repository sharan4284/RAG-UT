@echo off
title ExcelFlow Windows Excel Agent Installer & Launcher
cd /d "%~dp0"
echo ============================================================
echo   ExcelFlow - Local Microsoft Excel Desktop Agent Setup
echo ============================================================
if not exist ".agent_venv\Scripts\python.exe" (
    echo Creating local virtual environment .agent_venv ...
    python -m venv .agent_venv
)
call .agent_venv\Scripts\activate.bat
pip install --quiet --upgrade pip
pip install --quiet -r requirements-agent.txt
echo.
echo Launching ExcelFlow Windows Excel Agent UI...
python excelflow_agent.py %*
