@echo off
chcp 65001 >nul
cd /d "%~dp0"
set "PYTHON_EXE=%~dp0.venv\Scripts\python.exe"
set "PYTHONUTF8=1"

if not exist "%PYTHON_EXE%" (
    echo Dang tao moi truong .venv...
    py -3 -m venv "%~dp0.venv"
    if errorlevel 1 (
        echo Khong tao duoc .venv. Hay kiem tra Python 3 da duoc cai dat.
        pause
        exit /b 1
    )
)

echo Dang cai thu vien Python can thiet vao .venv...
"%PYTHON_EXE%" -m pip install -r "%~dp0requirements.txt"
pause
