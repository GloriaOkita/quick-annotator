#!/bin/bash
# 快速标注器 — 主启动脚本（双击运行）

DIR="$(cd "$(dirname "$0")" && pwd)"
export PYTHONPATH="$DIR:$PYTHONPATH"

# 检查是否已完成初始化
if [ ! -f "$DIR/.setup_done" ]; then
    echo "首次运行，正在初始化..."
    bash "$DIR/setup.command"
    if [ $? -ne 0 ]; then
        echo "初始化失败，请检查错误信息"
        read -p "按回车键退出..."
        exit 1
    fi
fi

echo "启动快速标注器..."
cd "$DIR"
python3 annotate_app.py

if [ $? -ne 0 ]; then
    echo ""
    echo "运行出错，请尝试重新运行 setup.command"
    read -p "按回车键退出..."
fi
