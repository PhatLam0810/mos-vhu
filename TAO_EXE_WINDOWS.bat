@echo off
setlocal enableextensions
chcp 65001 >nul
cd /d "%~dp0"
if not exist "auth_config.json" (
    echo [ERROR] Missing administrator auth_config.json
    echo Copy the functioning file from the previous MOS version into this folder before building.
    pause
    exit /b 1
)
py -3 -c "import json,pathlib,sys; p=pathlib.Path('auth_config.json'); v=json.loads(p.read_text(encoding='utf-8-sig')); url=str(v.get('server_url','')); ok=url.startswith('https://') and len(url)>13 and not any(s in url for s in ('localhost','YOUR_','example.')); sys.exit(0 if ok else 1)"
if errorlevel 1 (
    echo [ERROR] The admin auth_config.json has no valid HTTPS LearnNest server URL.
    echo Please copy your already-working MOS server config to this folder.
    pause
    exit /b 2
)
echo Installing Windows dependencies ...
py -3 -m pip install --upgrade -r requirements.txt "pyinstaller>=6.6"
if errorlevel 1 goto :error
set PYTHONDONTWRITEBYTECODE=1
set PYTHONIOENCODING=utf-8
echo Building the single-click standalone Windows EXE ...
py -3 -m PyInstaller --noconfirm --clean --onefile --windowed --name MOS_TTTH_VHU --icon "assets\mos_vhu.ico" --add-data "moslab\catalog.json;moslab" --add-data "sources;sources" --add-data "support;support" --add-data "assets;assets" --add-data "auth_config.json;private" --hidden-import win32timezone --collect-submodules win32com --collect-submodules win32comext run.py
if errorlevel 1 goto :error
if not exist "dist\MOS_TTTH_VHU.exe" goto :error
echo [OK] EXE generated: %~dp0dist\MOS_TTTH_VHU.exe
echo Students only need the EXE (plus Microsoft Word/Excel desktop installed).
echo Do not distribute the administrator's auth_config.json, teacher_keys or source code.
pause
exit /b 0
:error
echo [FAILED] Windows EXE build did not complete. Review the output above.
pause
exit /b 3
