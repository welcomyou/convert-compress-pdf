@echo off
echo Installing dependencies...
pip install -r requirements.txt >nul 2>&1
if %errorlevel% neq 0 (
    echo Failed to install dependencies.
    pause
    exit /b
)

echo.
echo Building Executable...
echo This may take a minute...
python -m PyInstaller --noconsole --onefile --name "DocxToPdfConverter" --collect-all tkinterdnd2 convert.py

if %errorlevel% neq 0 (
    echo.
    echo !!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
    echo Build failed!
    echo Check if the file is open or locked.
    echo !!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
    pause
    exit /b
)

echo.
echo ========================================================
echo Build Success!
echo The executable is located in the "dist" folder:
echo dist\DocxToPdfConverter.exe
echo ========================================================
pause
