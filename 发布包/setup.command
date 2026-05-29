#!/bin/bash
# 快速标注器 — 首次安装脚本（双击运行一次即可）

DIR="$(cd "$(dirname "$0")" && pwd)"
echo "========================================"
echo "  快速标注器 — 环境初始化"
echo "========================================"
echo ""

# 检查 Python3
if ! command -v python3 &> /dev/null; then
    echo "未找到 Python3，正在安装 Xcode Command Line Tools..."
    xcode-select --install 2>/dev/null
    echo "请在弹窗中点击「安装」，完成后重新运行此脚本。"
    read -p "按回车键退出..."
    exit 1
fi

PYTHON=$(command -v python3)
echo "Python: $PYTHON ($(python3 --version))"

# 安装 pip 依赖
echo ""
echo "安装 Python 依赖..."
python3 -m pip install --user requests openpyxl playwright 2>&1 | tail -3

# 安装 Chromium 浏览器
echo ""
echo "安装浏览器组件（约170MB，仅首次需要）..."
python3 -m playwright install chromium 2>&1 | tail -5

# 标记安装完成
touch "$DIR/.setup_done"

echo ""
echo "========================================"
echo "  初始化完成！"
echo "  以后直接双击「快速标注器.command」即可"
echo "========================================"
read -p "按回车键退出..."
