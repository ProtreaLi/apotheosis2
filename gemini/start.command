#!/bin/bash
# Excel参数对比处理工具 - 双击启动
cd "$(dirname "$0")"

echo "==============================================="
echo "  Excel参数对比处理工具"
echo "==============================================="
echo ""

# 检查 Python3
if ! command -v python3 &> /dev/null; then
    echo "❌ 未找到 python3，请先安装 Python 3"
    echo "   下载地址: https://www.python.org/downloads/"
    read -p "按回车键退出..."
    exit 1
fi

# 检查并安装依赖
echo "📦 检查依赖..."
python3 -c "import flask" 2>/dev/null && python3 -c "import openpyxl" 2>/dev/null
if [ $? -ne 0 ]; then
    echo "📥 正在安装依赖 (flask, openpyxl)..."
    pip3 install flask openpyxl --quiet
    if [ $? -ne 0 ]; then
        echo "❌ 依赖安装失败，请手动执行: pip3 install flask openpyxl"
        read -p "按回车键退出..."
        exit 1
    fi
    echo "✅ 依赖安装完成"
fi

echo ""
echo "🚀 启动服务..."
echo ""
echo "  打开浏览器访问: http://127.0.0.1:5001"
echo ""
echo "  按 Ctrl+C 停止服务"
echo ""

python3 app.py

read -p "按回车键退出..."
