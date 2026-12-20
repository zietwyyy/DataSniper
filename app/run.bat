@echo off
chcp 65001 >nul
setlocal EnableExtensions
cd /d "%~dp0"
title DataSniper - Sale Leads Scraper

echo ========================================================
echo   DATASNIPER - Khoi dong cong cu cao Sale Leads
echo ========================================================
echo.

REM 1. Kiem tra va tao moi truong ao (venv)
if not exist "venv\Scripts\python.exe" (
    echo [1/4] Dang tao moi truong ao Python (venv)...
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
                echo [LOI] Khong tim thay Python tren may! Vui long cai Python 3.10+ va tick "Add Python to PATH".
                pause
                exit /b 1
            )
            python -m venv venv
        )
    )
    if errorlevel 1 (
        echo [LOI] Khong the tao venv.
        pause
        exit /b 1
    )
) else (
    echo [1/4] Da co moi truong ao (venv).
)

set "VENV_PY=venv\Scripts\python.exe"

REM 2. Kiem tra va cai dat thu vien trong requirements.txt
"%VENV_PY%" -c "import playwright, pandas, openpyxl, rich, customtkinter" >nul 2>&1
if errorlevel 1 (
    echo [2/4] Dang cai dat thu vien tu requirements.txt...
    "%VENV_PY%" -m pip install --upgrade pip >nul 2>&1
    "%VENV_PY%" -m pip install -r requirements.txt
    if errorlevel 1 (
        echo [LOI] Cai dat thu vien that bai. Vui long kiem tra mang Internet.
        pause
        exit /b 1
    )
) else (
    echo [2/4] Cac thu vien da duoc cai dat day du.
)

REM 3. Kiem tra va cai dat trinh duyet Chromium cho Playwright
"%VENV_PY%" -c "import os, sys; from playwright.sync_api import sync_playwright; p=sync_playwright().start(); path=p.chromium.executable_path; p.stop(); sys.exit(0 if os.path.exists(path) else 1)" >nul 2>&1
if errorlevel 1 (
    echo [3/4] Dang tai trinh duyet Chromium cho Playwright (chi tai 1 lan)...
    "%VENV_PY%" -m playwright install chromium
    if errorlevel 1 (
        echo [LOI] Khong the cai dat Chromium cho Playwright.
        pause
        exit /b 1
    )
) else (
    echo [3/4] Trinh duyet Chromium da san sang.
)

REM 4. Chay scraper.py
echo [4/4] Dang mo DataSniper...
echo.
"%VENV_PY%" scraper.py

echo.
pause
