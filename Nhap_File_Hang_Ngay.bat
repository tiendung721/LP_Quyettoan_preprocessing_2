@echo off
chcp 65001 >nul
cd /d "%~dp0"
set "PYTHON_EXE=%~dp0.venv\Scripts\python.exe"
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

"%PYTHON_EXE%" "%~dp0scripts\ocr_json_store.py" commit
echo.
echo Neu co loi, xem file scripts\last_commit_result.txt
echo.
pause
