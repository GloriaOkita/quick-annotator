#!/bin/bash
# 快速标注器 — 终端版（稳定版，不含GUI）
DIR="$(cd "$(dirname "$0")" && pwd)"
export PYTHONPATH="$DIR:$PYTHONPATH"

if [ ! -f "$DIR/.setup_done" ]; then
    echo "首次运行，正在初始化..."
    bash "$DIR/setup.command"
    if [ $? -ne 0 ]; then
        echo "初始化失败"
        read -p "按回车退出..."
        exit 1
    fi
fi

cd "$DIR"
python3 annotate_terminal.py
read -p "按回车退出..."
