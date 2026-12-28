@echo off
chcp 65001 >nul
echo ========================================================
echo   KRX MarketLeaders - Stock Returns Comparison Dashboard
echo ========================================================
echo.
cd /d "%~dp0"
python -m streamlit run app.py --server.headless false %*
pause
