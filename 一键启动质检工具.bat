@echo off
chcp 65001 >nul
title 文稿与排版质检工具 - 后端服务控制台

set "ROOT_DIR=%~dp0"
set "BACKEND_DIR=%ROOT_DIR%backend"
set "VENV_ACTIVATE=%BACKEND_DIR%\venv\Scripts\activate.bat"
set "FRONTEND_HTML=%ROOT_DIR%frontend\index.html"

echo ==================================================
echo         正在启动「文稿与排版质检工具」...
echo ==================================================
echo.

if not exist "%VENV_ACTIVATE%" (
    echo [错误] 未找到虚拟环境激活脚本：
    echo        %VENV_ACTIVATE%
    echo 请先在 backend 目录中创建虚拟环境并安装依赖。
    echo.
    pause
    exit /b 1
)

if not exist "%FRONTEND_HTML%" (
    echo [警告] 未找到前端页面：%FRONTEND_HTML%
)

cd /d "%BACKEND_DIR%"
call "%VENV_ACTIVATE%"

echo [1/2] 已激活 Python 虚拟环境
echo [2/2] 正在打开浏览器并启动 FastAPI 服务 (http://127.0.0.1:8000) ...
echo.
echo 提示：保持此窗口开启即可正常使用，关闭此窗口或按 Ctrl+C 可停止服务。
echo ==================================================
echo.

if exist "%FRONTEND_HTML%" (
    start "" "%FRONTEND_HTML%"
)

uvicorn main:app --host 127.0.0.1 --port 8000

echo.
echo 后端服务已停止。
pause
