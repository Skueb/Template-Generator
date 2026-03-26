@echo off
TITLE Template Generator - Setup
echo ========================================
echo   Template Generator - Setup
echo ========================================
echo.

:: 1. Install fonts (requires admin)
echo [Step 1/2] Installing fonts...
echo.
net session >nul 2>&1
if %errorlevel% neq 0 (
    echo [!] Font installation requires Administrator privileges.
    echo     Run "install-fonts.bat" as Administrator separately.
    echo     Skipping font installation...
    echo.
) else (
    call "%~dp0install-fonts.bat"
    echo.
)

:: 2. Python venv + dependencies
echo [Step 2/2] Setting up Python environment...
echo.
if not exist ".venv" (
    echo Creating virtual environment...
    python -m venv .venv
)
echo Installing dependencies...
.venv\Scripts\pip install -r requirements.txt
echo.

echo ========================================
echo   Setup complete!
echo.
echo   - Run "run.bat" to start the app
echo   - If fonts aren't working, run
echo     "install-fonts.bat" as Administrator
echo ========================================
pause
