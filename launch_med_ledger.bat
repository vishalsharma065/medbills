@echo off
title SDH Sherghatty - Medicine Stock Ledger App
cd /d "%~dp0"
echo =======================================================
echo   Starting SDH Sherghatty Medicine Stock Ledger App...
echo   Open in browser: http://127.0.0.1:8001
echo =======================================================

where py >nul 2>&1
if %ERRORLEVEL% equ 0 (
    py start_app.py 8001
    pause
    exit /b
)

where python >nul 2>&1
if %ERRORLEVEL% equ 0 (
    python start_app.py 8001
    pause
    exit /b
)

if exist "C:\Users\visha\AppData\Local\Programs\Python\Python313\python.exe" (
    "C:\Users\visha\AppData\Local\Programs\Python\Python313\python.exe" start_app.py 8001
    pause
    exit /b
)

echo ERROR: Python was not found on your system!
pause
