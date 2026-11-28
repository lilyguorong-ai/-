@echo off
chcp 65001 >nul
cd /d "%~dp0"
where python >nul 2>nul
if errorlevel 1 (
  echo 没有找到 Python，请先安装 Python 3.10 以上版本并勾选 Add to PATH。
  pause & exit /b 1
)
python -m pip install -r requirements.txt >nul 2>nul
start "" pythonw main.py
