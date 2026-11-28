#!/bin/bash
# 错题本助手 · 打包成 macOS 的 .app（双击运行）
cd "$(dirname "$0")" || exit 1

echo "======================================"
echo "   错题本助手  -  打包成 .app"
echo "======================================"
echo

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
    echo "[错误] 没找到带 tkinter 的 Python 3。"
    echo "请到 https://www.python.org/downloads/macos/ 安装 Python 3（安装包版自带 tkinter）。"
    read -n 1 -s -r -p "按任意键关闭..."
    exit 1
fi

if [ ! -d .venv ]; then
    "$PY" -m venv .venv || { echo "[错误] 创建虚拟环境失败"; read -n 1 -s; exit 1; }
fi
# shellcheck disable=SC1091
source .venv/bin/activate

echo "[1/3] 安装打包依赖..."
python -m pip install -q --upgrade pip >/dev/null 2>&1
python -m pip install -q -r requirements.txt pyinstaller || {
    echo "[错误] 依赖安装失败，请检查网络。"
    read -n 1 -s -r -p "按任意键关闭..."
    exit 1
}

echo "[2/3] 打包中（约 1~2 分钟，请勿关闭窗口）..."
rm -rf build dist
python -m PyInstaller --noconfirm --clean --windowed \
    --name "错题本助手" \
    --icon assets/app.icns \
    --osx-bundle-identifier com.cuoti.helper \
    --hidden-import docx --hidden-import PIL.Image --hidden-import PIL.ImageOps \
    main.py || {
    echo "[错误] 打包失败。"
    read -n 1 -s -r -p "按任意键关闭..."
    exit 1
}

echo "[3/3] 签个名，免得系统提示「已损坏」..."
codesign --force --deep --sign - "dist/错题本助手.app" 2>/dev/null && echo "      已完成临时签名" || echo "      签名跳过（不影响运行）"

# 打一个 zip，方便发给别的 Mac
ditto -c -k --sequesterRsrc --keepParent "dist/错题本助手.app" "dist/错题本助手-mac.zip" 2>/dev/null

echo
echo "完成！"
echo "  App:  $(pwd)/dist/错题本助手.app"
echo "  压缩包：$(pwd)/dist/错题本助手-mac.zip"
echo
echo "第一次打开如果提示「无法验证开发者」，右键点 .app 选「打开」即可。"
echo "数据会存在 ~/Documents/错题本助手。"
open dist 2>/dev/null
read -n 1 -s -r -p "按任意键关闭窗口..."
