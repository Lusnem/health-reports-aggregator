@echo off
chcp 65001 >nul
python -m pip install --quiet openpyxl xlrd msoffcrypto-tool pywin32
python "%~dp0HealthReports_Aggregator_V5_9_13_exp.py"
pause
