@echo off
chcp 65001 >nul
setlocal
cd /d "%~dp0"

echo ==========================================
echo   错题本助手 - 打包成 exe
echo ==========================================
echo.

where python >nul 2>nul
if errorlevel 1 (
    echo [错误] 没有找到 Python。
    echo 请先到 https://www.python.org/downloads/ 下载安装 Python 3.10 或以上版本，
    echo 安装时务必勾选 "Add Python to PATH"，然后重新双击本文件。
    pause
    exit /b 1
)

echo [1/3] 安装依赖...
python -m pip install --upgrade pip >nul 2>nul
python -m pip install -r requirements.txt pyinstaller
if errorlevel 1 (
    echo [错误] 依赖安装失败，请检查网络后重试。
    pause
    exit /b 1
)

echo.
echo [2/3] 开始打包（约 1-2 分钟，请勿关闭窗口）...
python -m PyInstaller --noconfirm --clean --onefile --noconsole ^
    --name "错题本助手" ^
    --icon "assets\app.ico" ^
    --hidden-import docx --hidden-import PIL.Image --hidden-import PIL.ImageOps ^
    main.py
if errorlevel 1 (
    echo [错误] 打包失败。
    pause
    exit /b 1
)

echo.
echo [3/3] 完成！
echo exe 位置：%~dp0dist\错题本助手.exe
echo 把 exe 复制到你想放的位置，双击即可运行，数据会存在 exe 旁边的「错题数据」文件夹。
pause
