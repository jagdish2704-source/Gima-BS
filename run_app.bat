@echo off
cd /d "%~dp0"
echo Setting default Admin credentials...
set ADMIN_USER=admin
set ADMIN_PASS=admin123
echo Starting TB-BS Automation App...
echo ---------------------------------------------------
echo Login with:
echo Username: admin
echo Password: admin123
echo ---------------------------------------------------
streamlit run app.py
pause
