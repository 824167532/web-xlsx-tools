@echo off
title 智能匹配工具启动中...

echo ================================
echo   正在检查 Python 环境...
echo ================================

:: 1. 检测 Python 命令（优先 python，其次 python3）
where python >nul 2>nul
if %errorlevel%==0 (
    set PYCMD=python
) else (
    where python3 >nul 2>nul
    if %errorlevel%==0 (
        set PYCMD=python3
    ) else (
        echo [错误] 未找到 Python，请先安装 Python 并添加到 PATH
        pause
        exit /b 1
    )
)

echo 使用的 Python: %PYCMD%

:: 2. 安装/更新依赖（使用 -q 静默，失败时显示错误）
echo.
echo ================================
echo   正在安装/更新依赖库...
echo ================================
%PYCMD% -m pip install -q fastapi uvicorn python-multipart pandas rapidfuzz openpyxl
if %errorlevel% neq 0 (
    echo [警告] 依赖安装可能失败，请手动执行: %PYCMD% -m pip install fastapi uvicorn python-multipart pandas rapidfuzz openpyxl
    pause
    exit /b 1
)
echo 依赖准备完成！

:: 3. 启动后端服务（新窗口）
echo.
echo ================================
echo   正在启动后端服务（端口 8001）...
echo ================================
start "匹配后端" %PYCMD% server.py

:: 4. 等待后端完全启动
echo 请稍候，等待服务就绪...
timeout /t 3 >nul

:: 5. 打开前端界面
echo.
echo ================================
echo   正在打开前端界面...
echo ================================
start "" "index.html"

echo.
echo 启动完成！如果浏览器没有自动打开，请手动打开 index.html
pause