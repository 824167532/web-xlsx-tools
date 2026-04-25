#!/bin/bash

echo "================================"
echo "  正在检查 Python 环境..."
echo "================================"

# 优先使用 python3，其次 python
if command -v python3 &>/dev/null; then
    PYCMD=python3
elif command -v python &>/dev/null; then
    PYCMD=python
else
    echo "[错误] 未找到 Python，请先安装 Python 3！"
    exit 1
fi

echo "使用的 Python: $PYCMD"

# 安装/更新依赖
echo ""
echo "================================"
echo "  正在安装/更新依赖库..."
echo "================================"
$PYCMD -m pip install -q fastapi uvicorn python-multipart pandas rapidfuzz openpyxl
if [ $? -ne 0 ]; then
    echo "[警告] 依赖安装失败，请手动执行: $PYCMD -m pip install fastapi uvicorn python-multipart pandas rapidfuzz openpyxl"
    exit 1
fi
echo "依赖准备完成！"

# 启动后端服务（后台运行）
echo ""
echo "================================"
echo "  正在启动后端服务（端口 8001）..."
echo "================================"
$PYCMD server.py &
SERVER_PID=$!

# 等待后端启动
sleep 2

# 打开前端界面
echo ""
echo "================================"
echo "  正在打开前端界面..."
echo "================================"
open index.html 2>/dev/null || xdg-open index.html 2>/dev/null || echo "请手动在浏览器中打开 index.html"

echo ""
echo "启动完成！关闭此终端会同时停止后端服务。"
echo "按 Ctrl+C 退出。"
wait $SERVER_PID