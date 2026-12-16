@echo off
cd /d "%~dp0"
if exist ".venv\Scripts\activate.bat" call ".venv\Scripts\activate.bat"
streamlit run auswertung_webapp.py --server.port 8501 --server.address localhost
pause