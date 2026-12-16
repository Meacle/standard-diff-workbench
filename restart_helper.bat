@echo off
chcp 65001 >nul
setlocal
rem Paths may contain spaces and non-ASCII names. chcp runs first, and
rem every path below is quoted. Commands use paths relative to this file
rem so a GBK console does not have to re-parse the folder name.
pushd "%~dp0."
if errorlevel 1 (
    echo [error] Cannot enter the script directory.
    pause
    exit /b 1
)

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

if exist "venv\Scripts\python.exe" (
    fc /b "requirements.txt" "venv\.installed_requirements" >nul 2>nul
    if errorlevel 1 (
        echo [2/3] Installing requirements.txt
        "venv\Scripts\python.exe" -m pip install --disable-pip-version-check -q -r "requirements.txt" -i https://pypi.tuna.tsinghua.edu.cn/simple
        if errorlevel 1 (
            "venv\Scripts\python.exe" -m pip install --disable-pip-version-check -q -r "requirements.txt"
        )
        copy /y "requirements.txt" "venv\.installed_requirements" >nul 2>nul
    ) else (
        echo [2/3] Requirements unchanged
    )
) else (
    echo venv missing, starting start.bat
    start "" "%~dp0start.bat"
    popd
    exit /b 0
)

echo [3/3] Starting http://127.0.0.1:8001
"venv\Scripts\python.exe" -m uvicorn app.main:app --host 127.0.0.1 --port 8001 --timeout-keep-alive 300 --log-level warning
set "RC=%ERRORLEVEL%"
popd
pause
exit /b %RC%
