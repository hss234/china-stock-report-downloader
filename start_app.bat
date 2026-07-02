@echo off
set "WORK_DIR=C:\Users\huangshanshan\WorkBuddy\2026-06-02-20-28-39"
set "STREAMLIT=C:\Users\huangshanshan\.workbuddy\binaries\python\envs\chem_finance\Scripts\streamlit.exe"

if not exist "%WORK_DIR%\app.py" (
    echo ERROR: app.py not found at %WORK_DIR%
    pause
    exit /b 1
)

if not exist "%STREAMLIT%" (
    echo ERROR: streamlit.exe not found
    echo Path: %STREAMLIT%
    pause
    exit /b 1
)

cd /d "%WORK_DIR%"
echo Starting... http://127.0.0.1:8501
"%STREAMLIT%" run app.py --server.headless true --browser.gatherUsageStats false
pause
