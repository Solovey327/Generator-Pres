@echo off
chcp 65001 > nul
title AI Legal Presenter
cd /d C:\Users\vanya\Projects\ai-presenter
call venv\Scripts\activate.bat
echo ========================================
echo   AI Legal Presenter
echo   http://localhost:8502
echo ========================================
start http://localhost:8502
streamlit run app.py --server.port 8502
