@echo off
:: Check if python is installed
python --version >nul 2>&1
if %errorlevel% neq 0 (
    echo Python is not installed or not in PATH. Please install Python.
    pause
    exit /b
)

echo Installing/Checking dependencies...
pip install -r requirements.txt
if %errorlevel% neq 0 (
    echo Failed to install dependencies.
    pause
    exit /b
)

cls
echo ===================================================
echo      Simple Doc/Docx/PDF to Folder Converter
echo ===================================================
python convert.py
pause
