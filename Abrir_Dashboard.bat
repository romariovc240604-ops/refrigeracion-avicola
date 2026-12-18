@echo off
chcp 65001 >nul
cd /d "%~dp0"
python -m streamlit run app_refrigeracion.py --server.address 0.0.0.0 --server.port 8503
pause
