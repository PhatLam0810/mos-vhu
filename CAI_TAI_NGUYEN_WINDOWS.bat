@echo off
chcp 65001 >nul
cd /d "%~dp0"
if not exist "%USERPROFILE%\Documents\MOS_VHU" mkdir "%USERPROFILE%\Documents\MOS_VHU"
xcopy /E /I /Y "%~dp0support\*" "%USERPROFILE%\Documents\MOS_VHU\" >nul
if errorlevel 1 (
  echo Khong sao chep duoc tai nguyen. Kiem tra quyen truy cap Documents.
) else (
  echo Tai nguyen da duoc sao chep vao Documents\MOS_VHU.
)
pause
