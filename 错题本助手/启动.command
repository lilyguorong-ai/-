#!/bin/bash
# 错题本助手 · macOS 启动脚本（双击运行）
cd "$(dirname "$0")" || exit 1

echo "======================================"
echo "   错题本助手  (macOS)"
echo "======================================"
echo

# 1. 找一个带 tkinter 的 python3
PY=""
for cand in python3 /usr/local/bin/python3 /opt/homebrew/bin/python3 /usr/bin/python3; do
    if command -v "$cand" >/dev/null 2>&1; then
        if "$cand" -c "import tkinter" >/dev/null 2>&1; then
            PY="$cand"
            break
        fi
    fi
done

if [ -z "$PY" ]; then
    echo "[错误] 没找到带图形界面的 Python 3。"
    echo
    echo "请到 https://www.python.org/downloads/macos/ 下载安装 Python 3（安装包版自带 tkinter），"
    echo "装好后重新双击本文件即可。"
    echo
    echo "（如果是用 Homebrew 装的，执行：brew install python-tk）"
    read -n 1 -s -r -p "按任意键关闭窗口..."
    exit 1
fi

echo "使用解释器：$PY  ($("$PY" -V 2>&1))"

# 2. 首次运行准备依赖，装在项目内的 .venv，不污染系统环境
if [ ! -d .venv ]; then
    echo "首次运行，正在准备运行环境（约 1 分钟）..."
    "$PY" -m venv .venv || { echo "[错误] 创建虚拟环境失败"; read -n 1 -s; exit 1; }
fi
# shellcheck disable=SC1091
source .venv/bin/activate
python -m pip install -q --upgrade pip >/dev/null 2>&1
if ! python -c "import docx, PIL" >/dev/null 2>&1; then
    echo "正在安装 python-docx / Pillow ..."
    python -m pip install -q -r requirements.txt || {
        echo "[错误] 依赖安装失败，请检查网络后重试。"
        read -n 1 -s -r -p "按任意键关闭..."
        exit 1
    }
fi

echo "启动中..."
exec python main.py
