@echo off
REM Abre a interface do simulador no navegador (http://localhost:8501)
cd /d "%~dp0"
python -m streamlit run app\app.py
pause
