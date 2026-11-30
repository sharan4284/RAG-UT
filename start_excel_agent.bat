@echo off
title ExcelFlow - Local Windows Excel COM Agent
echo Starting ExcelFlow Windows Interactive Excel COM Agent on http://127.0.0.1:8765 ...
cd /d "%~dp0backend"
if exist "venv\Scripts\activate.bat" (call venv\Scripts\activate.bat)
python excel_agent.py
