@echo off
chcp 65001 > nul
echo ========================================================
echo   40_ETFscreener Deploy to Oracle Cloud
echo ========================================================
python "%~dp0deploy_oracle.py"
pause
