@echo off
echo ========================================
echo   ICHITA Template Generator
echo ========================================
echo.

REM Check if venv exists
if not exist ".venv" (
    echo Creating virtual environment...
    python -m venv .venv
    echo Installing dependencies...
    .venv\Scripts\pip install -r requirements.txt
    echo.
)

echo Starting Template Generator...
echo Open your browser at http://localhost:8501
echo.
.venv\Scripts\streamlit run app.py
pause
