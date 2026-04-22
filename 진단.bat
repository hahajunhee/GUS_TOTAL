@echo off
chcp 65001 >nul
cd /d "%~dp0"

echo ================================================
echo Environment Check
echo ================================================
echo.
echo [1] Python locations
where py
where python
where pythonw
echo.
echo [2] Python version
py --version 2>&1
echo.
echo [3] Required packages
py -c "import pandas; print('pandas', pandas.__version__)"
py -c "import openpyxl; print('openpyxl', openpyxl.__version__)"
py -c "import pythoncom; print('pythoncom OK')"
py -c "import win32com.client; print('win32com OK')"
py -c "import tkinter; print('tkinter OK')"
echo.
echo [4] Script syntax check
py -c "import ast; ast.parse(open('xlsapp.py', encoding='utf-8').read()); print('syntax OK')"
echo.
echo ================================================
pause
