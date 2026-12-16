@echo off
chcp 65001 >nul
setlocal EnableDelayedExpansion
set "APP_DIR=%~dp0"
if "%APP_DIR:~-1%"=="\" set "APP_DIR=%APP_DIR:~0,-1%"
cd /d "%APP_DIR%"
title Standard Diff Workbench - restart helper

echo ==========================================================
echo     Hot update restart (port 8001)
echo ==========================================================
echo.

set "OLD_PID=%~1"
timeout /t 2 /nobreak >nul
if not "%OLD_PID%"=="" (
    taskkill /PID "%OLD_PID%" /F >nul 2>nul
)

for /f "tokens=5" %%a in ('netstat -ano ^| findstr /r /c:"127.0.0.1:8001 .*LISTENING"') do (
    if not "%%a"=="0" (
        echo [1/3] Stopping old server PID=%%a
        taskkill /PID %%a /F >nul 2>nul
    )
)
timeout /t 1 /nobreak >nul

set "VPY=%APP_DIR%\venv\Scripts\python.exe"
if exist "%VPY%" (
    fc /b "%APP_DIR%\requirements.txt" "%APP_DIR%\venv\.installed_requirements" >nul 2>nul
    if errorlevel 1 (
        echo [2/3] Installing requirements.txt
        "%VPY%" -m pip install --disable-pip-version-check -q -r "%APP_DIR%\requirements.txt" -i https://pypi.tuna.tsinghua.edu.cn/simple
        if errorlevel 1 (
            "%VPY%" -m pip install --disable-pip-version-check -q -r "%APP_DIR%\requirements.txt"
        )
        copy /y "%APP_DIR%\requirements.txt" "%APP_DIR%\venv\.installed_requirements" >nul 2>nul
    ) else (
        echo [2/3] Requirements unchanged
    )
) else (
    echo venv missing, starting start.bat
    start "" "%APP_DIR%\start.bat"
    exit /b 0
)

echo [3/3] Starting http://127.0.0.1:8001
"%VPY%" -m uvicorn app.main:app --host 127.0.0.1 --port 8001 --timeout-keep-alive 300 --log-level warning
pause
exit /b 0
