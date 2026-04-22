@echo off
chcp 65001 >nul
cd /d "%~dp0"

REM Try python first (usually 3.12 with pandas on this machine)
where python >nul 2>&1
if %errorlevel%==0 (
    python -c "import pandas" >nul 2>&1
    if not errorlevel 1 (
        python "%~dp0\xlsapp.py"
        goto end
    )
)

REM Try py -3.12 explicitly
py -3.12 -c "import pandas" >nul 2>&1
if not errorlevel 1 (
    py -3.12 "%~dp0\xlsapp.py"
    goto end
)

REM Try py -3.13
py -3.13 -c "import pandas" >nul 2>&1
if not errorlevel 1 (
    py -3.13 "%~dp0\xlsapp.py"
    goto end
)

REM Try default py
py -c "import pandas" >nul 2>&1
if not errorlevel 1 (
    py "%~dp0\xlsapp.py"
    goto end
)

echo ================================================
echo [ERROR] No Python with required packages found.
echo ================================================
echo Required: pandas, openpyxl, pywin32
echo.
echo To install, open cmd and run one of:
echo   python -m pip install pandas openpyxl pywin32
echo   py -3.12 -m pip install pandas openpyxl pywin32
echo.
pause
goto :eof

:end
if errorlevel 1 (
    echo.
    echo ================================================
    echo An error occurred. See the message above.
    echo ================================================
    pause
)
