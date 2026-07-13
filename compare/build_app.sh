#!/bin/bash
# ──────────────────────────────────────────────────────────
# 打包脚本：将 compare_excel.py 打包为 macOS .app 应用
# 输出位置：当前目录（compare/）
# ──────────────────────────────────────────────────────────
set -e
cd "$(dirname "$0")"

echo "🔧 安装依赖..."
pip3 install -q -r requirements.txt

echo "🧹 清理旧的打包文件..."
rm -rf build_temp dist "Excel列比较工具.app"

echo "📦 开始打包..."
python3 -m PyInstaller \
    --name "Excel列比较工具" \
    --onedir \
    --windowed \
    --distpath . \
    --workpath build_temp \
    --specpath build_temp \
    --osx-bundle-identifier "com.compare.excel" \
    compare_excel.py

echo "🧹 清理临时文件..."
rm -rf build_temp

echo ""
echo "✅ 打包完成！"
echo "📂 应用位置: $(pwd)/Excel列比较工具.app"
echo ""
echo "💡 双击 .app 即可运行，也可以拖到 /Applications 安装"
