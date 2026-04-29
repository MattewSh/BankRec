@echo off
title Bank Reconciliation Suite — Valsoft
cd /d "%~dp0"
echo.
echo  ============================================
echo    Bank Reconciliation Suite — Valsoft Corp
echo  ============================================
echo.
echo  Starting app, please wait...
echo.
start "" "http://localhost:8501"
streamlit run app.py --server.headless true --browser.gatherUsageStats false
pause
