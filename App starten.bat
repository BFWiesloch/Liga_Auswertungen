@echo off
cd /d "%~dp0"
python -m streamlit run auswertung_webapp.py --server.port 8501 --server.address localhost
pause