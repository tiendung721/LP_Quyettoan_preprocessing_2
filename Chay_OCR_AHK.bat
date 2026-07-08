@echo off
chcp 65001 >nul
cd /d "%~dp0"
set "PYTHON_EXE=%~dp0.venv\Scripts\python.exe"
set "AHK_SCRIPT=%~dp0scripts\ocr_right_menu.ahk"
set "PYTHONUTF8=1"

if not exist "%PYTHON_EXE%" (
    echo Chua co .venv, dang tao va cai thu vien...
    py -3 -m venv "%~dp0.venv"
    if errorlevel 1 (
        echo Khong tao duoc .venv. Hay chay Cai_Thu_Vien.bat truoc.
        pause
        exit /b 1
    )
    "%PYTHON_EXE%" -m pip install -r "%~dp0requirements.txt"
)

powershell -NoProfile -ExecutionPolicy Bypass -Command "Get-CimInstance Win32_Process | Where-Object { $_.Name -like 'AutoHotkey*.exe' -and $_.CommandLine -like '*ocr_right_menu.ahk*' } | ForEach-Object { Stop-Process -Id $_.ProcessId -Force }"

start "" "%AHK_SCRIPT%"
