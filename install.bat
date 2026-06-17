@echo off
chcp 65001 >nul
cd /d "%~dp0"
echo ========================================
echo Paper Reading Agent - 安装依赖
echo ========================================
echo.
python --version >nul 2>nul
if errorlevel 1 (
    echo 未检测到 Python。
    echo 请先安装 Python 3.10 或 3.11，并勾选 Add Python to PATH。
    pause
    exit /b 1
)
python -m pip install --upgrade pip
python -m pip install -r requirements.txt
if errorlevel 1 (
    echo.
    echo 依赖安装失败，请复制上方报错信息进行排查。
    pause
    exit /b 1
)
echo.
echo 安装完成。以后直接双击 start.bat 即可启动。
pause
