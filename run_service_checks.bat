@echo off
setlocal

rem Always run from the folder this script lives in.
cd /d "%~dp0"

echo Installing required Python packages if needed...
py -3 -m pip install --quiet openpyxl python-docx reportlab
if errorlevel 1 (
    echo Failed to install required packages.
    pause
    exit /b 1
)

echo Creating service checks report...
py -3 service_checks_report.py %*
if errorlevel 1 (
    echo Report generation failed. See the message above.
    pause
    exit /b 1
)

echo.
echo Done. See the output folder.
pause
