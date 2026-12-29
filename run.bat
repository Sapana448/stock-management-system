@echo off
rem ---------------------------------------------------------------------------
rem  Smart Stock Management System - double-click this file to run everything.
rem    run.bat                         uses data\stock_system.xlsx
rem    run.bat --file data\my_shop.xlsx   uses another workbook
rem    run.bat --date 2026-12-10       reports for another day
rem  Close the workbook in Excel BEFORE running (Python must be able to save it).
rem ---------------------------------------------------------------------------
cd /d "%~dp0"

if not exist "venv\Scripts\python.exe" (
    echo The Python environment was not found.
    echo Open README.md and follow "First-time setup", then try again.
    echo.
    pause
    exit /b 1
)

echo Close the workbook in Excel first if it is open.
echo Running... (the first run can take a little longer)
echo.

"venv\Scripts\python.exe" main.py --open %*

if errorlevel 1 (
    echo.
    echo *** The run stopped because of a problem. Read the message above. ***
    echo *** More detail: logs\app.log ***
) else (
    echo.
    echo Finished. Your reports are in the "reports" folder.
)
echo.
pause
