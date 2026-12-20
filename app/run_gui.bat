@echo off
chcp 65001 >nul
setlocal EnableExtensions
cd /d "%~dp0"
title DataSniper - Khoi dong lan dau

echo ==============================================================
echo   DATASNIPER - Dang kiem tra & cai dat moi truong tu dong
echo   (Chi can cho 1-2 phut o lan dau tien mo ung dung!)
echo ==============================================================
echo.

if not exist "venv\Scripts\python.exe" (
    echo [1/3] Dang tao moi truong Python rieng cho ung dung...
    py -3.13 --version >nul 2>&1
    if not errorlevel 1 (
        py -3.13 -m venv venv
    ) else (
        py -3 --version >nul 2>&1
        if not errorlevel 1 (
            py -3 -m venv venv
        ) else (
            python --version >nul 2>&1
            if errorlevel 1 (
                echo.
                echo [CHUA CO PYTHON] May tinh nay chua cai Python 3!
                echo Huong dan 2 buoc don gian:
                echo   1. Tai Python tai: https://www.python.org/downloads/
                echo   2. Khi cai, TICK VAO O "Add python.exe to PATH" roi bam Install Now!
                echo   3. Cai xong quay lai nhap dup DataSniper la chay ngay.
                echo.
                set /p OPEN_PY="Ban co muon mo trang tai Python ngay bay gio? (y/n): "
                if /i "%OPEN_PY%"=="y" start "" "https://www.python.org/downloads/"
                pause
                exit /b 1
            )
            python -m venv venv
        )
    )
    if errorlevel 1 (
        echo [LOI] Khong the tao venv. Vui long thu lai hoac lien he nguoi gui tool.
        pause
        exit /b 1
    )
) else (
    echo [1/3] Da co moi truong Python (venv).
)

set "VENV_PY=venv\Scripts\python.exe"
set "VENV_PYW=venv\Scripts\pythonw.exe"

"%VENV_PY%" -c "import playwright, pandas, openpyxl, rich, customtkinter" >nul 2>&1
if errorlevel 1 (
    echo [2/3] Dang tai va cai dat thu vien can thiet...
    "%VENV_PY%" -m pip install --upgrade pip >nul 2>&1
    "%VENV_PY%" -m pip install -r requirements.txt
    if errorlevel 1 (
        echo [LOI] Khong the cai thu vien. Vui long kiem tra ket noi mang Internet!
        pause
        exit /b 1
    )
) else (
    echo [2/3] Thu vien da san sang.
)

"%VENV_PY%" -c "import os, sys; from playwright.sync_api import sync_playwright; p=sync_playwright().start(); path=p.chromium.executable_path; p.stop(); sys.exit(0 if os.path.exists(path) else 1)" >nul 2>&1
if errorlevel 1 (
    echo [3/3] Dang tai trinh duyet Chromium (chi tai 1 lan)...
    "%VENV_PY%" -m playwright install chromium
    if errorlevel 1 (
        echo [LOI] Khong the tai trinh duyet Chromium. Vui long kiem tra mang Internet!
        pause
        exit /b 1
    )
) else (
    echo [3/3] Trinh duyet Chromium da san sang.
)

echo OK>"%cd%\.deps_ready"

REM Tu dong an thu muc app/, gan icon thu muc STRONG DATA & tao shortcut ngoai Desktop
for %%I in ("%cd%\..") do set "ROOT_DIR=%%~fI"
if exist "%ROOT_DIR%\DataSniper.exe" (
    powershell -NoProfile -ExecutionPolicy Bypass -File "%cd%\setup_desktop.ps1" -RootDir "%ROOT_DIR%" >nul 2>&1
    echo [4/4] Da gan icon thu muc & tao bieu tuong DataSniper ngoai Desktop!
)

echo.
echo [HOAN TAT] Dang mo giao dien DataSniper...
if exist "%VENV_PYW%" (
    start "" "%VENV_PYW%" "%cd%\gui.py"
) else (
    start "" "%VENV_PY%" "%cd%\gui.py"
)
timeout /t 1 >nul
exit /b 0
