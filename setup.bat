@echo off
title Setup - Intelligent Multimodal RAG Automation
echo ========================================================
echo   Setting up Intelligent Multimodal RAG Automation
echo ========================================================
echo.

echo [1/4] Installing Python requirements...
pip install -r backend\requirements.txt
pip install reportlab

echo [2/4] Initializing environment config...
if not exist backend\.env (
    copy backend\.env.example backend\.env
)

echo [3/4] Installing Frontend NPM dependencies...
cd frontend
call npm install
cd ..

echo [4/4] Generating Demo Dataset (PDFs and Diagrams)...
python demo_data\create_demo_images.py
python demo_data\create_demo_pdfs.py

echo.
echo ========================================================
echo   Setup Complete!
echo   Run start.bat to launch the application.
echo ========================================================
pause
