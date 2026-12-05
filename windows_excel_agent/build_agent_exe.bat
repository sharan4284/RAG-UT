@echo off
cd /d "%~dp0"
pip install pyinstaller -r requirements-agent.txt
pyinstaller --noconfirm --onefile --windowed --name ExcelFlowAgent --paths ..\\backend --add-data "..\\backend\\app\\core\\config.py;app\\core" --add-data "..\\backend\\app\\services\\excel_automation.py;app\\services" excelflow_agent.py
echo Built standalone Windows executable at dist\ExcelFlowAgent.exe
