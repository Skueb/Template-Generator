@echo off
SETLOCAL EnableExtensions
TITLE Template Generator - Font Installer (All Fonts)

echo ====================================================
echo      Template Generator - Font Installer
echo      TH Aeonik (6) + TH Slussen (10) = 16 fonts
echo ====================================================
echo.

:: Check admin
net session >nul 2>&1
if %errorlevel% neq 0 (
    echo [ERROR] Please right-click and "Run as Administrator"
    echo.
    pause
    exit /b
)

set "SRC=%~dp0fonts"
set "DEST=%SystemRoot%\Fonts"
set "REG=HKLM\SOFTWARE\Microsoft\Windows NT\CurrentVersion\Fonts"
set COUNT=0

echo ── TH Aeonik (ICHITA) ──────────────────────────
echo.

call :install "TH-Aeonik-Regular.otf"       "TH Aeonik (OpenType)"
call :install "TH-Aeonik-Bold.otf"          "TH Aeonik Bold (OpenType)"
call :install "TH-Aeonik-BoldItalic.otf"    "TH Aeonik Bold Italic (OpenType)"
call :install "TH-Aeonik-Light.otf"         "TH Aeonik Light (OpenType)"
call :install "TH-Aeonik-LightItalic.otf"   "TH Aeonik Light Italic (OpenType)"
call :install "TH-Aeonik-RegularItalic.otf" "TH Aeonik Italic (OpenType)"

echo.
echo ── TH Slussen (SRYA) ───────────────────────────
echo.

call :install "TH-Slussen-Regular.otf"        "TH Slussen (OpenType)"
call :install "TH-Slussen-RegularItalic.otf"  "TH Slussen Italic (OpenType)"
call :install "TH-Slussen-Medium.otf"         "TH Slussen Medium (OpenType)"
call :install "TH-Slussen-MediumItalic.otf"   "TH Slussen Medium Italic (OpenType)"
call :install "TH-Slussen-Semibold.otf"       "TH Slussen Semibold (OpenType)"
call :install "TH-Slussen-SemiboldItalic.otf" "TH Slussen Semibold Italic (OpenType)"
call :install "TH-Slussen-Bold.otf"           "TH Slussen Bold (OpenType)"
call :install "TH-Slussen-BoldItalic.otf"     "TH Slussen Bold Italic (OpenType)"
call :install "TH-Slussen-Light.otf"          "TH Slussen Light (OpenType)"
call :install "TH-Slussen-LightItalic.otf"    "TH Slussen Light Italic (OpenType)"

echo.
echo ====================================================
echo   Installed %COUNT% fonts.
echo   Please restart Microsoft Word if it's open.
echo ====================================================
pause
exit /b

:: ── Subroutine: install a single font ──
:install
set "FILE=%~1"
set "NAME=%~2"
if exist "%SRC%\%FILE%" (
    copy /y "%SRC%\%FILE%" "%DEST%\" >nul 2>&1
    reg add "%REG%" /v "%NAME%" /t REG_SZ /d "%FILE%" /f >nul 2>&1
    set /a COUNT+=1
    echo   [OK] %NAME%
) else (
    echo   [--] %FILE% not found
)
exit /b
