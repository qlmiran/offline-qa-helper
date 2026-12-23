@echo off
chcp 65001 >nul
set "ROOT=%~dp0"

set "TEMP=%ROOT%tmp"
set "TMP=%ROOT%tmp"
set "PYTHONNOUSERSITE=1"
set "PYTHONDONTWRITEBYTECODE=1"
set "HF_HUB_OFFLINE=1"
set "TESSDATA_PREFIX=%ROOT%ocr\tessdata"
set "PATH=%ROOT%ocr;%ROOT%py;%PATH%"

if not exist "%ROOT%tmp" mkdir "%ROOT%tmp"

if not exist "%ROOT%py\python.exe" (
    echo [ERROR] Portable Python not found: %ROOT%py\python.exe
    echo Run setup.bat first on a PC with internet.
    pause
    exit /b 1
)

"%ROOT%py\python.exe" "%ROOT%app\main.py"
if errorlevel 1 (
    echo [ERROR] Program exited with an error. Check %ROOT%tmp\app.log
    pause
)
