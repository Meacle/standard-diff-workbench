@echo off
chcp 65001 >nul
setlocal
cd /d "%~dp0"
title 沃尔玛 Protocol 标准换版差异对比工作台

echo ==============================================================
echo     沃尔玛 Protocol 标准换版差异对比工作台  一键启动 (8001)
echo ==============================================================
echo.

rem ---------- 1. 查找 Python 3.9+ ----------
set "PY="
py -3 -c "import sys; sys.exit(0 if sys.version_info >= (3, 9) else 1)" >nul 2>nul
if not errorlevel 1 set "PY=py -3"
if defined PY goto have_python
python -c "import sys; sys.exit(0 if sys.version_info >= (3, 9) else 1)" >nul 2>nul
if not errorlevel 1 set "PY=python"
if defined PY goto have_python
goto no_python

:have_python
echo [1/3] 已找到 Python 环境
if exist "venv\Scripts\python.exe" goto have_venv
echo       首次运行：正在创建独立虚拟环境 venv，约需 10-30 秒……
%PY% -m venv venv
if errorlevel 1 goto venv_fail

:have_venv
set "VPY=venv\Scripts\python.exe"

rem ---------- 2. 安装依赖（仅在 requirements.txt 变动时执行） ----------
fc /b requirements.txt "venv\.installed_requirements" >nul 2>nul
if not errorlevel 1 goto deps_ok
echo [2/3] 正在安装依赖库，首次约需 1-3 分钟，请耐心等待……
"%VPY%" -m pip install --disable-pip-version-check -q -r requirements.txt -i https://pypi.tuna.tsinghua.edu.cn/simple
if not errorlevel 1 goto deps_installed
echo       国内镜像连接失败，正在自动切换官方源重试……
"%VPY%" -m pip install --disable-pip-version-check -q -r requirements.txt
if errorlevel 1 goto pip_fail
:deps_installed
copy /y requirements.txt "venv\.installed_requirements" >nul
:deps_ok
echo [2/3] 依赖库已就绪

rem ---------- 3. 检查端口并启动服务 ----------
netstat -ano | findstr /r /c:"127.0.0.1:8001 .*LISTENING" >nul
if errorlevel 1 goto start_server
echo.
echo [提示] 端口 8001 已被占用，对比工作台可能已在后台运行，正在直接打开浏览器……
echo        如果页面未正常加载，请关闭旧的黑色命令行窗口后重新双击 start.bat。
start "" http://127.0.0.1:8001
pause
exit /b 0

:start_server
echo [3/3] 正在启动对比工作台，浏览器将自动打开 http://127.0.0.1:8001
echo.
echo       *** 使用期间请保持本窗口开启；关闭本窗口即退出服务 ***
echo.
set "OPEN_BROWSER=http://127.0.0.1:8001"
"%VPY%" -m uvicorn app.main:app --host 127.0.0.1 --port 8001 --timeout-keep-alive 300 --log-level warning
echo.
echo [错误] 工作台服务已停止。如上方有红色报错，请截图联系支持人员。
pause
exit /b 1

:no_python
echo [错误] 未检测到 Python 3.9 或更高版本。
echo.
echo   解决办法：
echo   1. 访问 https://www.python.org/downloads/ 下载安装 Python 3.11 或 3.12；
echo   2. 安装界面第一页务必勾选 "Add python.exe to PATH"；
echo   3. 安装完成后，重新双击本文件 start.bat。
echo.
pause
exit /b 1

:venv_fail
echo [错误] 创建虚拟环境 venv 失败。
echo   可能原因：当前目录无写入权限，或 Python 安装不完整。
echo   解决办法：将文件夹移动到 D:\ 等普通目录，或重新安装 Python 后重试。
pause
exit /b 1

:pip_fail
echo.
echo [错误] 依赖库安装失败。
echo   可能原因：网络无法访问 Python 软件源，或公司代理拦截。
echo   解决办法：
echo   1. 检查网络连通性后重新双击 start.bat；
echo   2. 若公司内网使用代理，请联系 IT 放行 pypi.tuna.tsinghua.edu.cn 或 pypi.org；
echo   3. 仍失败可删除项目下的 venv 文件夹后重试。
pause
exit /b 1
