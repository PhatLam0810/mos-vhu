@echo off
setlocal
chcp 65001 >nul
cd /d "%~dp0"
py -3 NGHIEM_THU_188_TASK_WINDOWS.py
if errorlevel 1 echo [CHUA DU DIEU KIEN] Can bo sung bai lam dung va sai, xem bao cao CSV.
pause
