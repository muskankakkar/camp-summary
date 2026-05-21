@echo off
chcp 65001 > nul
echo.
echo ================================================
echo   ALIMCO Camp Summary Report Generator
echo ================================================
echo.

:: Check if streamlit is installed
python -c "import streamlit" 2>nul
if errorlevel 1 (
    echo Installing required packages...
    pip install streamlit pandas openpyxl numpy
    echo.
)

echo Starting Camp Summary App...
echo Open your browser at: http://localhost:8502
echo.
echo Press CTRL+C to stop the app.
echo.

streamlit run camp_summary_app.py --server.port 8502 --server.headless false

pause
