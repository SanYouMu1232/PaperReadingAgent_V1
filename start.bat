@echo off
chcp 65001 >nul
cd /d "%~dp0"
echo ========================================
echo Paper Reading Agent
echo ========================================
echo.
echo 正在启动网页，请稍等...
echo 如果浏览器没有自动打开，请访问：http://localhost:8501
echo.
python -m streamlit run app.py --server.address localhost --server.port 8501
pause
