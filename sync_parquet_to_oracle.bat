@echo off
chcp 65001 > nul
echo ========================================================
echo   Parquet (historical + investor_flow) Sync to Oracle
echo ========================================================
echo.
cd /d "%~dp0"
python "%~dp0sync_parquet_to_oracle.py"
pause
