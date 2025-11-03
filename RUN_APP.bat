@echo off
cls
echo ===============================================
echo KAMPALA UNIVERSITY TRANSPORT MANAGEMENT SYSTEM
echo MASAKA CAMPUS
echo ===============================================
echo.
echo Starting application...
echo.
echo If this is your first time running:
echo    1. Make sure you have installed: pip install -r requirements.txt
echo    2. Go to "Manage Lecturers" to add your lecturers
echo    3. Go to "Settings" to set default payment amounts
echo.
echo The application will open in your web browser...
echo.
echo To stop the application, close this window or press Ctrl+C
echo ===============================================
echo.

cd /d %~dp0
streamlit run transport_manager.py

pause

