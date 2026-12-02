@echo off
chcp 65001 >nul
cd /d "%~dp0"
py -3 KIEM_TRA_FILE_DAP_AN.py
pause
