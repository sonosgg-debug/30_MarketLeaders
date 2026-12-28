@echo off
chcp 65001 > nul
echo ========================================================
echo   30_MarketLeaders Deploy to Oracle Cloud (Port 8530)
echo ========================================================
python "%~dp0deploy_oracle.py"
pause
